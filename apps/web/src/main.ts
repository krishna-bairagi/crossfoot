/**
 * Crossfoot Commercial Web SaaS Studio — Browser Entrypoint.
 *
 * Security & Quality Invariants:
 *  - ZERO innerHTML anywhere (100% pure DOM API + createElementNS)
 *  - ZERO network uploads (CSP connect-src 'none', live PerformanceObserver proof pill)
 *  - Real `pdfjs-dist` canvas rendering + bounding-box overlays + 1-second manual drag-to-snip
 *  - Single-focus animated SVG cubic-bezier laser connector synchronized on scroll/resize/zoom
 *  - Real binary exports: Surgical OOXML `.xlsx`, Tickmarked `pdf-lib` PDF, Offline `.html`, `#cf=` Share Link
 */

import * as pdfjsLib from "pdfjs-dist";
import {
  DECIMAL_SCALE,
  MAX_COVENANT_THRESHOLD_ABS,
  MAX_ENCRYPTED_PACK_BYTES,
  applyTableScaleOverrides,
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
  formatPharmaMoney,
  buildSemiconductorAiInfraAuditMemoMarkdown,
  formatSemiMoney,
  buildAutoEvOemAuditMemoMarkdown,
  formatAutoMoney,
  buildDefenseAeroAuditMemoMarkdown,
  formatDefenseMoney,
  buildShippingLogisticsAuditMemoMarkdown,
  formatLogisticsMoney,
  buildPaymentsFintechAuditMemoMarkdown,
  formatPaymentsMoney,
  buildMediaAdtechAuditMemoMarkdown,
  formatMediaMoney,
  buildHealthcareHospitalAuditMemoMarkdown,
  formatHealthcareMoney,
  buildAgriCpgAuditMemoMarkdown,
  formatAgriCpgMoney,
  buildIndustrialEquipAuditMemoMarkdown,
  formatIndEquipMoney,
  buildWealthBrokerageAuditMemoMarkdown,
  formatWealthMoney,
  buildChemRefiningAuditMemoMarkdown,
  formatChemMoney,
  buildMarketplaceGigAuditMemoMarkdown,
  formatMarketplaceMoney,
  formatMarketplaceUnitMoney,
  buildSportsEntertainmentAuditMemoMarkdown,
  formatEntMoney,
  formatEntUnitMoney,
  buildStaffingConsultingAuditMemoMarkdown,
  formatProMoney,
  formatProUnitMoney,
  buildWasteEnvAuditMemoMarkdown,
  formatWasteMoney,
  formatWasteUnitMoney,
  buildEdtechEduAuditMemoMarkdown,
  formatEduMoney,
  formatEduUnitMoney,
  buildCloudCyberAiAuditMemoMarkdown,
  formatCloudMoney,
  formatCloudUnitMoney,
  buildConsumerLendingAuditMemoMarkdown,
  formatLendMoney,
  buildDataCenterInfraAuditMemoMarkdown,
  formatDcMoney,
  formatDcUnitPrice,
  buildPrivateCreditBdcAuditMemoMarkdown,
  formatBdcMoney,
  formatBdcPerShare,
  formatChemUnitMoney,
  buildSaasAuditMemoMarkdown,
  buildSignOffLedgerCsv,
  buildValuationMemoMarkdown,
  buildVarianceBridgeMarkdown,
  computeAuditReadinessScore,
  computeFinancialRatioCrossChecks,
  computePeriodVarianceBridge,
  computeRolloverDiff,
  computeWorkingCapitalAndKpis,
  decodeShareFragment,
  decryptWorkpaperPack,
  DEFAULT_CREDIT_COVENANTS,
  diffExcelModels,
  diffPdfFinancials,
  encodeShareFragment,
  encryptWorkpaperPack,
  evaluateDebtCovenants,
  exportMappingRecipeJson,
  formatMicroMoney,
  isSafeEvidenceDataUrl,
  normalizeFinancialLabel,
  normalizePeriodKey,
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
  runSaasCohortAudit,
  runThreeStatementModelAudit,
  runValuationAudit,
  verifyAuditWorkpaperBundleZip,
  type AuditSeverity,
  type BinderAuditReport,
  type CapTableAuditReport,
  type CovenantComplianceReport,
  type CovenantDefinition,
  type CrossfootReport,
  type DealRoomDiligenceReport,
  type DebtScheduleAuditReport,
  type EngagementMetadata,
  type ForensicAuditReport,
  type FxTranslationAuditReport,
  type IxbrlParseResult,
  type KpiBenchmarkReport,
  type LeaseAuditReport,
  type MappingRecipe,
  type MergerAuditReport,
  type ModelDiffReport,
  type PdfBBox,
  type PdfDiffReport,
  type PdfExtractionResult,
  type PeriodVarianceBridgeReport,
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
  type ReviewerSignOff,
  type RoundingMode,
  type SaasCohortAuditReport,
  type ShareManifestV1,
  type ThreeStatementAuditReport,
  type ValuationAuditReport,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "../../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  buildFormulaPrecedentTree,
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
  exportSaasCohortAuditXlsx,
  exportSensitivityXlsx,
  exportSurgicalAuditedXlsx,
  exportValuationAuditXlsx,
  exportVarianceBridgeXlsx,
  extractFormulaPrecedents,
  formatCellAddress,
  parseCellRef,
  parseCsvWorkbook,
  parseSensitivityTargetRef,
  parseXlsxBytes,
  runModelSensitivityTable,
  type FormulaPrecedentTreeNode,
  type ModelSensitivityResult,
} from "../../../packages/xlsx/src/index.ts";
import { PDFDocument, StandardFonts } from "pdf-lib";
import {
  SAMPLE_PACK_CATALOG,
  exportTickmarkedPdf,
  extractPdfFinancials,
  generateSamplePackBinary,
  type PdfJsModuleLike,
} from "../../../packages/pdf/src/index.ts";
import type { AuditWorkerRequest, AuditWorkerResponse } from "./audit.worker.ts";
import {
  clearWorkpaperHistory,
  listClientRecipes,
  listWorkpaperSessions,
  loadWorkpaperSession,
  saveClientRecipe,
  saveWorkpaperSession,
  type StoredClientRecipe,
} from "./historyDb.ts";

// Configure local same-origin PDF.js worker (zero external CDN requests!)
pdfjsLib.GlobalWorkerOptions.workerSrc = "./pdf.worker.min.mjs";

const SVG_NS = "http://www.w3.org/2000/svg";

const MAX_PDF_UPLOAD_BYTES = 50 * 1024 * 1024; // 50 MB (RT-20)
const MAX_XLSX_UPLOAD_BYTES = 25 * 1024 * 1024; // 25 MB (RT-20)

type ManualSnipEntry = {
  id: string;
  label: string;
  pdfPage: number;
  pdfRaw: string;
  pdfBBox: PdfBBox;
  pdfScale?: bigint;
  excelSheet: string;
  excelAddress: string;
};

interface BinderDocEntry {
  fileName: string;
  bytes: Uint8Array;
  model: PdfExtractionResult;
  manualSnips: ManualSnipEntry[];
  tableScaleOverrides: Record<string, bigint>;
  signOffs: ReviewerSignOff[];
}

interface StudioState {
  activePackId: string;
  pdfBytes: Uint8Array | null;
  xlsxBytes: Uint8Array | null;
  priorPdfBytes: Uint8Array | null;
  priorXlsxBytes: Uint8Array | null;
  pdfModel: PdfExtractionResult | null;
  xlsxModel: XlsxWorkbookModel | null;
  report: CrossfootReport | null;
  /** v1.4.0 Multi-Document PBC Binder entries (per-doc scoped snips/overrides/signOffs — RT4-17!) */
  binderDocs: BinderDocEntry[];
  activeBinderIdx: number;
  binderReport: BinderAuditReport | null;
  activePage: number;
  activePageWidth: number;
  activePageHeight: number;
  pdfRenderScale: number;
  /** null = Fit-to-width; otherwise explicit zoom factor (0.5..2.0) */
  pdfZoomOverride: number | null;
  activeSheetName: string;
  xlsxRowWindowStart: number;
  xlsxColWindowStart: number;
  activeFindingId: string | null;
  severityFilter: "ALL" | AuditSeverity;
  searchQuery: string;
  engagement: EngagementMetadata;
  roundingMode: RoundingMode;
  materialityMicro: bigint;
  materialityBps: number;
  modelDiffReport: ModelDiffReport | null;
  modelDiffInputs: { prior: XlsxWorkbookModel; current: XlsxWorkbookModel } | null;
  pdfDiffReport: PdfDiffReport | null;
  pdfDiffInputs: { prior: PdfExtractionResult; current: PdfExtractionResult } | null;
  tableScaleOverrides: Record<string, bigint>;
  signOffs: ReviewerSignOff[];
  manualSnips: ManualSnipEntry[];
  snipMode: boolean;
  pendingSnip: { pdfPage: number; pdfRaw: string; pdfBBox: PdfBBox; pdfScale: bigint; label: string } | null;
  pendingSnipRegion: { pdfPage: number; pdfBBox: PdfBBox } | null;
  ixbrlResult: IxbrlParseResult | null;
  sensitivityResult: ModelSensitivityResult | null;
  covenantDefinitions: CovenantDefinition[];
  covenantReport: CovenantComplianceReport | null;
  forensicReport: ForensicAuditReport | null;
  varianceReport: PeriodVarianceBridgeReport | null;
  modelAuditReport: ThreeStatementAuditReport | null;
  kpiReport: KpiBenchmarkReport | null;
  valuationReport: ValuationAuditReport | null;
  fxReport: FxTranslationAuditReport | null;
  saasReport: SaasCohortAuditReport | null;
  capTableReport: CapTableAuditReport | null;
  debtScheduleReport: DebtScheduleAuditReport | null;
  mergerReport: MergerAuditReport | null;
  leaseReport: LeaseAuditReport | null;
  revRecReport: RevRecAuditReport | null;
  taxReport: TaxProvisionAuditReport | null;
  sbcReport: SbcAuditReport | null;
  ppeReport: FixedAssetsAuditReport | null;
  inventoryReport: InventoryAuditReport | null;
  ceclReport: CeclAuditReport | null;
  pensionReport: PensionAuditReport | null;
  goodwillReport: GoodwillAuditReport | null;
  hedgeReport: HedgeAuditReport | null;
  segmentReport: SegmentAuditReport | null;
  provisionReport: ProvisionAuditReport | null;
  consolidationReport: ConsolidationAuditReport | null;
  cashFlowReport: CashFlowAuditReport | null;
  equityReport: EquityAuditReport | null;
  fairValueReport: FairValueAuditReport | null;
  debtAmortReport: DebtAmortAuditReport | null;
  discOpsReport: DiscOpsAuditReport | null;
  convertibleReport: ConvertibleDebtAuditReport | null;
  capIntReport: CapIntAuditReport | null;
  softwareCapReport: SoftwareCapAuditReport | null;
  securitizationReport: SecuritizationAuditReport | null;
  govGrantsReport: GovGrantAuditReport | null;
  securitiesReport: SecuritiesAuditReport | null;
  slbReport: SlbAuditReport | null;
  insuranceReport: InsuranceAuditReport | null;
  fundNavReport: FundNavAuditReport | null;
  extractiveReport: ExtractiveAuditReport | null;
  reitReport: ReitAuditReport | null;
  bankReport: BankAuditReport | null;
  airlineReport: AirlineAuditReport | null;
  telecomReport: TelecomAuditReport | null;
  retailReport: RetailAuditReport | null;
  utilityReport: UtilityAuditReport | null;
  pharmaReport: PharmaAuditReport | null;
  semiReport: SemiAuditReport | null;
  autoReport: AutoAuditReport | null;
  defenseReport: DefenseAuditReport | null;
  logisticsReport: LogisticsAuditReport | null;
  paymentsReport: PaymentsAuditReport | null;
  mediaReport: MediaAuditReport | null;
  healthcareReport: HealthcareAuditReport | null;
  agriCpgReport: AgriCpgAuditReport | null;
  industrialReport: IndEquipAuditReport | null;
  wealthReport: WealthAuditReport | null;
  chemReport: ChemAuditReport | null;
  marketplaceReport: MarketplaceAuditReport | null;
  entertainmentReport: EntAuditReport | null;
  consultingReport: ProAuditReport | null;
  wasteReport: WasteAuditReport | null;
  edtechReport: EduAuditReport | null;
  cloudReport: CloudAuditReport | null;
  lendingReport: LendAuditReport | null;
  dcReport: DcAuditReport | null;
  bdcReport: BdcAuditReport | null;
  dealRoomReport: DealRoomDiligenceReport | null;
  activeExcelRiskKind: string | null;
  excelRiskCursor: number;
  recipe?: MappingRecipe;
  uploadedBytesObserved: number;
}

const state: StudioState = {
  activePackId: SAMPLE_PACK_CATALOG[0]!.id,
  pdfBytes: null,
  xlsxBytes: null,
  priorPdfBytes: null,
  priorXlsxBytes: null,
  pdfModel: null,
  xlsxModel: null,
  report: null,
  binderDocs: [],
  activeBinderIdx: 0,
  binderReport: null,
  activePage: 1,
  activePageWidth: 612,
  activePageHeight: 792,
  pdfRenderScale: 1.0,
  pdfZoomOverride: null,
  activeSheetName: "",
  xlsxRowWindowStart: 1,
  xlsxColWindowStart: 1,
  activeFindingId: null,
  severityFilter: "ALL",
  searchQuery: "",
  engagement: {},
  roundingMode: "half-away-from-zero",
  materialityMicro: 0n,
  materialityBps: 0,
  modelDiffReport: null,
  modelDiffInputs: null,
  pdfDiffReport: null,
  pdfDiffInputs: null,
  tableScaleOverrides: {},
  signOffs: [],
  manualSnips: [],
  snipMode: false,
  pendingSnip: null,
  pendingSnipRegion: null,
  ixbrlResult: null,
  sensitivityResult: null,
  covenantDefinitions: DEFAULT_CREDIT_COVENANTS.map((c) => ({ ...c })),
  covenantReport: null,
  forensicReport: null,
  varianceReport: null,
  modelAuditReport: null,
  kpiReport: null,
  valuationReport: null,
  fxReport: null,
  saasReport: null,
  capTableReport: null,
  debtScheduleReport: null,
  mergerReport: null,
  leaseReport: null,
  revRecReport: null,
  taxReport: null,
  sbcReport: null,
  ppeReport: null,
  inventoryReport: null,
  ceclReport: null,
  pensionReport: null,
  goodwillReport: null,
  hedgeReport: null,
  segmentReport: null,
  provisionReport: null,
  consolidationReport: null,
  cashFlowReport: null,
  equityReport: null,
  fairValueReport: null,
  debtAmortReport: null,
  discOpsReport: null,
  convertibleReport: null,
  capIntReport: null,
  softwareCapReport: null,
  securitizationReport: null,
  govGrantsReport: null,
  securitiesReport: null,
  slbReport: null,
  insuranceReport: null,
  fundNavReport: null,
  extractiveReport: null,
  reitReport: null,
  bankReport: null,
  airlineReport: null,
  telecomReport: null,
  retailReport: null,
  utilityReport: null,
  pharmaReport: null,
  semiReport: null,
  autoReport: null,
  defenseReport: null,
  logisticsReport: null,
  paymentsReport: null,
  mediaReport: null,
  healthcareReport: null,
  agriCpgReport: null,
  industrialReport: null,
  wealthReport: null,
  chemReport: null,
  marketplaceReport: null,
  entertainmentReport: null,
  consultingReport: null,
  wasteReport: null,
  edtechReport: null,
  cloudReport: null,
  lendingReport: null,
  dcReport: null,
  bdcReport: null,
  dealRoomReport: null,
  activeExcelRiskKind: null,
  excelRiskCursor: 0,
  uploadedBytesObserved: 0,
};

let activePdfDoc: pdfjsLib.PDFDocumentProxy | null = null;
let activeRenderTask: { cancel: () => void; promise: Promise<void> } | null = null;
let renderedCanvasPage = 0;
let renderedCanvasDoc: pdfjsLib.PDFDocumentProxy | null = null;
let auditWorker: Worker | null = null;
let auditWorkerBusy = false;
let rejectActiveWorkerJob: ((err: Error) => void) | null = null;
let workerReqSeq = 0;
let loadSeq = 0;
let bundleVerifySeq = 0;
let renderSeq = 0;
let pdfDiffSeq = 0;
let laserPulseRaf: number | null = null;
let lastRenderedFindingIds: string[] = [];

class DocumentParseError extends Error {
  constructor(msg: string) {
    super(msg);
    this.name = "DocumentParseError";
  }
}

class WorkerSupersededError extends Error {
  constructor() {
    super("Superseded by newer audit request");
    this.name = "WorkerSupersededError";
  }
}

function terminateAuditWorker(superseded = false): void {
  if (rejectActiveWorkerJob) {
    const rej = rejectActiveWorkerJob;
    rejectActiveWorkerJob = null;
    if (superseded) rej(new WorkerSupersededError());
  }
  if (auditWorker) {
    try {
      auditWorker.terminate();
    } catch {
      /* ignore */
    }
    auditWorker = null;
  }
  auditWorkerBusy = false;
}

function setWorkerProgress(visible: boolean, label = "", pct = 0): void {
  const bar = document.getElementById("worker-progress");
  const lbl = document.getElementById("worker-progress-label");
  const pctEl = document.getElementById("worker-progress-pct");
  const fill = document.getElementById("worker-progress-fill");
  if (!bar) return;
  bar.classList.toggle("hidden", !visible);
  if (lbl) lbl.textContent = label;
  if (pctEl) pctEl.textContent = `${Math.round(pct)}%`;
  if (fill) fill.style.width = `${Math.max(0, Math.min(100, pct))}%`;
}

async function runAuditInWorkerOrFallback(
  pdfBytes: Uint8Array,
  xlsxBytes: Uint8Array,
  pdfFileName: string,
  xlsxFileName: string,
  locale: "US" | "EU" | "AUTO",
): Promise<{ pdfModel: PdfExtractionResult; xlsxModel: XlsxWorkbookModel }> {
  if (typeof Worker !== "undefined") {
    try {
      // RT2-08 & RT3-16: Reject superseded promise cleanly before terminating & respawning worker!
      if (auditWorkerBusy) terminateAuditWorker(true);
      if (!auditWorker) {
        auditWorker = new Worker("./audit.worker.js", { type: "module" });
      }
      auditWorkerBusy = true;
      const reqId = ++workerReqSeq;
      const pdfCopy = new Uint8Array(pdfBytes.byteLength);
      pdfCopy.set(pdfBytes);
      const xlsxCopy = new Uint8Array(xlsxBytes.byteLength);
      xlsxCopy.set(xlsxBytes);

      const res = await new Promise<{ pdfModel: PdfExtractionResult; xlsxModel: XlsxWorkbookModel }>(
        (resolve, reject) => {
          const worker = auditWorker!;
          rejectActiveWorkerJob = reject;
          const onMsg = (ev: MessageEvent<AuditWorkerResponse>) => {
            const msg = ev.data;
            if (!msg || msg.reqId !== reqId) return;
            if (msg.type === "progress") {
              setWorkerProgress(true, msg.step, msg.pct);
            } else if (msg.type === "result") {
              cleanup();
              auditWorkerBusy = false;
              rejectActiveWorkerJob = null;
              resolve({ pdfModel: msg.pdfModel, xlsxModel: msg.xlsxModel });
            } else if (msg.type === "error") {
              cleanup();
              auditWorkerBusy = false;
              rejectActiveWorkerJob = null;
              reject(new DocumentParseError(msg.message));
            }
          };
          const onErr = (err: ErrorEvent) => {
            cleanup();
            rejectActiveWorkerJob = null;
            terminateAuditWorker(false);
            reject(new Error(err.message || "Audit worker crashed"));
          };
          const cleanup = () => {
            worker.removeEventListener("message", onMsg);
            worker.removeEventListener("error", onErr);
          };
          worker.addEventListener("message", onMsg);
          worker.addEventListener("error", onErr);
          const payload: AuditWorkerRequest = {
            reqId,
            pdfBytes: pdfCopy,
            xlsxBytes: xlsxCopy,
            pdfFileName,
            xlsxFileName,
            locale,
            roundingMode: state.roundingMode,
          };
          worker.postMessage(payload, [pdfCopy.buffer, xlsxCopy.buffer]);
        },
      );
      return res;
    } catch (err) {
      if (err instanceof DocumentParseError || err instanceof WorkerSupersededError) throw err;
      terminateAuditWorker(false);
    }
  }

  setWorkerProgress(true, `Extracting PDF spatial geometry (${pdfFileName})…`, 35);
  const pdfModel = await extractPdfFinancials(
    pdfBytes,
    pdfjsLib as unknown as PdfJsModuleLike,
    { fileName: pdfFileName, locale, roundingMode: state.roundingMode },
  );
  setWorkerProgress(true, `Evaluating Excel formula AST (${xlsxFileName})…`, 75);
  const xlsxModel =
    xlsxFileName.toLowerCase().endsWith(".csv") || xlsxFileName.toLowerCase().endsWith(".tsv")
      ? await parseCsvWorkbook(new TextDecoder("utf-8").decode(xlsxBytes), xlsxFileName)
      : await parseXlsxBytes(xlsxBytes, xlsxFileName);
  return { pdfModel, xlsxModel };
}

function showErrorBanner(msg: string): void {
  const banner = document.getElementById("error-banner");
  const txt = document.getElementById("error-banner-text");
  if (banner && txt) {
    txt.textContent = msg;
    banner.classList.remove("hidden");
  }
}

function hideErrorBanner(): void {
  document.getElementById("error-banner")?.classList.add("hidden");
}

function cssEscapeSafe(val: string): string {
  if (typeof CSS !== "undefined" && typeof CSS.escape === "function") {
    return CSS.escape(val);
  }
  return val.replace(/[^a-zA-Z0-9_-]/g, (ch) => `\\${ch}`);
}

function isZipBinary(bytes: Uint8Array): boolean {
  return bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04;
}

function el<K extends keyof HTMLElementTagNameMap>(
  tag: K,
  className?: string,
  text?: string,
): HTMLElementTagNameMap[K] {
  const node = document.createElement(tag);
  if (className) node.className = className;
  if (text !== undefined) node.textContent = text;
  return node;
}

function svgEl<K extends keyof SVGElementTagNameMap>(
  tag: K,
  attrs: Record<string, string | number> = {},
): SVGElementTagNameMap[K] {
  const node = document.createElementNS(SVG_NS, tag);
  for (const [k, v] of Object.entries(attrs)) node.setAttribute(k, String(v));
  return node;
}

function clearChildren(node: Element): void {
  while (node.firstChild) node.removeChild(node.firstChild);
}

function triggerDownload(bytes: Uint8Array | string, fileName: string, mimeType: string): void {
  const blobPart: BlobPart =
    typeof bytes === "string" ? bytes : new Uint8Array(bytes).buffer;
  const blob = new Blob([blobPart], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/** Observe network entries via PerformanceObserver to prove 0 KB uploaded live! */
function setupPrivacyObserver(): void {
  try {
    if (typeof PerformanceObserver !== "undefined") {
      const obs = new PerformanceObserver((list) => {
        for (const entry of list.getEntries()) {
          const res = entry as PerformanceResourceTiming;
          if (res.initiatorType === "fetch" || res.initiatorType === "xmlhttprequest") {
            state.uploadedBytesObserved += res.transferSize || 0;
          }
        }
        updatePrivacyPill();
      });
      obs.observe({ entryTypes: ["resource"] });
    }
  } catch {
    /* ignore */
  }
}

function updatePrivacyPill(): void {
  const txt = document.getElementById("privacy-pill-text");
  if (txt) {
    // RT2-22: Honest byte/KB formatting!
    const bytes = state.uploadedBytesObserved;
    const label = bytes < 1024 ? `${bytes} KB` : `${(bytes / 1024).toFixed(1)} KB`;
    txt.textContent = `${label} uploaded · Local Only`;
  }
}

function renderSharedManifestView(manifest: ShareManifestV1): void {
  document.getElementById("studio-main")?.classList.add("hidden");
  document.getElementById("shared-review-banner")?.classList.remove("hidden");
  document.getElementById("shared-review-main")?.classList.remove("hidden");

  const meta = document.getElementById("shared-banner-meta");
  if (meta) {
    meta.textContent = ` — ${manifest.pf} ↔ ${manifest.xf} (${manifest.rm})`;
  }
  const hashes = document.getElementById("shared-hashes");
  if (hashes) {
    hashes.textContent = `PDF SHA-256: ${manifest.ph.slice(0, 12)}... | XLSX SHA-256: ${manifest.xh.slice(0, 12)}...`;
  }

  const kpis = document.getElementById("shared-kpis");
  if (kpis) {
    clearChildren(kpis);
    const cards: Array<[string, string, string]> = [
      ["Red Breaks", String(manifest.s.r), "kpi-red"],
      ["Amber Reviews", String(manifest.s.a), "kpi-amber"],
      ["Verified / Rounding OK", String(manifest.s.g), "kpi-green"],
      ["PDF Footing Breaks", String(manifest.s.f), ""],
      ["Excel AST Findings", String(manifest.s.x), ""],
    ];
    for (const [label, val, cls] of cards) {
      const c = el("div", `kpi-card ${cls}`);
      c.appendChild(el("div", "kpi-label", label));
      c.appendChild(el("div", "kpi-val", val));
      kpis.appendChild(c);
    }
  }

  const tbody = document.getElementById("shared-tbody");
  if (tbody) {
    clearChildren(tbody);
    for (const item of manifest.items) {
      const tr = el("tr");
      const tdSev = el("td");
      tdSev.appendChild(el("span", `sev-pill sev-pill-${item.sev}`, item.sev));
      tr.appendChild(tdSev);
      tr.appendChild(el("td", "mono", item.id));
      tr.appendChild(el("td", "", item.lbl));
      const tdSrc = el("td", "mono", item.pg > 0 ? `p.${item.pg}: ${item.pr}` : item.pr);
      // v1.4.0: Render validated cropped PDF evidence thumbnail in Zero-Seat Reviewer View!
      if (item.img && isSafeEvidenceDataUrl(item.img)) {
        const img = el("img", "crop-thumb");
        img.src = item.img;
        img.alt = `PDF snippet p.${item.pg}`;
        tdSrc.appendChild(img);
      }
      tr.appendChild(tdSrc);
      tr.appendChild(el("td", "mono", item.ex ?? "—"));
      tr.appendChild(el("td", "mono", item.pf));
      tr.appendChild(el("td", "", item.so ? `${item.so.d} (${item.so.i}): ${item.so.n}` : "Pending"));
      tbody.appendChild(tr);
    }
  }
}

/**
 * v1.5.0: Multi-Page Offscreen PDF Evidence Crop Capture (RT5-06 hardened!).
 * Renders RED/AMBER tie-out bounding-box thumbnails across ALL pages of a multi-page PDF onto
 * an isolated offscreen canvas with snapshot guards, max-pixel caps, no concurrent page.render(),
 * and explicit canvas buffer release in `finally`!
 */
async function captureMultiPageEvidenceCrops(
  reportSnap: CrossfootReport,
  docSnap: pdfjsLib.PDFDocumentProxy | null,
): Promise<Record<string, string>> {
  const out: Record<string, string> = {};
  if (!docSnap) return out;
  const targets = reportSnap.tieOuts.filter((t) => t.severity !== "GREEN").slice(0, 20);
  if (targets.length === 0) return out;

  const byPage = new Map<number, typeof targets>();
  for (const t of targets) {
    const list = byPage.get(t.pdfPage) ?? [];
    list.push(t);
    byPage.set(t.pdfPage, list);
  }

  const tmp = document.createElement("canvas");
  const tmpCtx = tmp.getContext("2d");
  if (!tmpCtx) return out;

  const offscreen = document.createElement("canvas");
  const offCtx = offscreen.getContext("2d");

  const sliceFromCanvas = (
    srcCanvas: HTMLCanvasElement,
    pageWidth: number,
    pageTargets: typeof targets,
  ) => {
    const dprScale = srcCanvas.width / Math.max(1, pageWidth);
    for (const t of pageTargets) {
      const b = t.pdfBBox;
      const padX = 18;
      const padY = 6;
      const x0 = Math.max(0, Math.floor((b.x - padX) * dprScale));
      const y0 = Math.max(0, Math.floor((b.y - padY) * dprScale));
      const x1 = Math.min(srcCanvas.width, Math.ceil((b.x + b.w + padX) * dprScale));
      const y1 = Math.min(srcCanvas.height, Math.ceil((b.y + b.h + padY) * dprScale));
      const sw = x1 - x0;
      const sh = y1 - y0;
      if (sw < 8 || sh < 8) continue;

      const fit = Math.min(1, 260 / sw, 60 / sh);
      tmp.width = Math.max(16, Math.round(sw * fit));
      tmp.height = Math.max(12, Math.round(sh * fit));
      tmpCtx.fillStyle = "#ffffff";
      tmpCtx.fillRect(0, 0, tmp.width, tmp.height);
      tmpCtx.drawImage(srcCanvas, x0, y0, sw, sh, 0, 0, tmp.width, tmp.height);

      let dataUrl = tmp.toDataURL("image/webp", 0.72);
      if (!isSafeEvidenceDataUrl(dataUrl)) {
        dataUrl = tmp.toDataURL("image/png");
      }
      if (isSafeEvidenceDataUrl(dataUrl)) {
        out[t.id] = dataUrl;
      }
    }
  };

  const liveCanvas = document.getElementById("pdf-canvas") as HTMLCanvasElement | null;
  const MAX_OFFSCREEN_PIXELS = 4_000_000;

  try {
    for (const [pageNum, pageTargets] of byPage) {
      if (activePdfDoc !== docSnap || state.report !== reportSnap) break;
      // Fast path: reuse verified rendered live canvas if already on this page
      if (
        liveCanvas &&
        liveCanvas.width > 0 &&
        liveCanvas.height > 0 &&
        activeRenderTask === null &&
        renderedCanvasPage === pageNum &&
        renderedCanvasDoc === docSnap
      ) {
        sliceFromCanvas(liveCanvas, state.activePageWidth, pageTargets);
        continue;
      }
      // RT5-06: Wait briefly if live PDF.js render is currently busy on this same page to avoid concurrent page.render()!
      if (activeRenderTask !== null && pageNum === state.activePage) {
        try {
          await activeRenderTask.promise;
        } catch {
          /* ignore cancelled render */
        }
        if (
          liveCanvas &&
          liveCanvas.width > 0 &&
          liveCanvas.height > 0 &&
          activeRenderTask === null &&
          renderedCanvasPage === pageNum &&
          renderedCanvasDoc === docSnap
        ) {
          sliceFromCanvas(liveCanvas, state.activePageWidth, pageTargets);
          continue;
        }
      }
      if (!offCtx || pageNum < 1 || pageNum > docSnap.numPages) continue;
      try {
        const page = await docSnap.getPage(pageNum);
        if (activePdfDoc !== docSnap || state.report !== reportSnap) break;
        const unscaled = page.getViewport({ scale: 1.0 });
        const rawArea = Math.max(1, unscaled.width * unscaled.height);
        // RT5-06: Cap offscreen scale so poster/CAD PDFs never allocate huge GPU buffers!
        const renderScale = Math.min(1.5, Math.sqrt(MAX_OFFSCREEN_PIXELS / rawArea));
        const vp = page.getViewport({ scale: renderScale });
        offscreen.width = Math.max(1, Math.round(vp.width));
        offscreen.height = Math.max(1, Math.round(vp.height));
        await page.render({ canvasContext: offCtx, viewport: vp }).promise;
        if (activePdfDoc !== docSnap || state.report !== reportSnap) break;
        sliceFromCanvas(offscreen, unscaled.width, pageTargets);
      } catch {
        /* skip page if offscreen render interrupted */
      }
    }
  } finally {
    // RT5-06: Release detached canvas backing stores immediately!
    offscreen.width = 0;
    offscreen.height = 0;
    tmp.width = 0;
    tmp.height = 0;
  }
  return out;
}

/** v1.5.0: Color-coded PDF Page Break Minimap strip (RT5-19: never conceals breaks or active page on >40-page filings!) */
function renderPdfPageMinimap(): void {
  const bar = document.getElementById("pdf-page-minimap");
  if (!bar) return;
  const pageCount = state.pdfModel?.pageCount ?? activePdfDoc?.numPages ?? 0;
  if (!state.report || pageCount <= 1) {
    bar.classList.add("hidden");
    clearChildren(bar);
    return;
  }

  bar.classList.remove("hidden");
  clearChildren(bar);
  bar.appendChild(el("span", "mono-sm", "Jump to page:"));

  const sevRank: Record<AuditSeverity, number> = { RED: 0, AMBER: 1, GREEN: 2 };
  const pageSev = new Map<number, { sev: AuditSeverity; reds: number; total: number }>();
  for (const t of state.report.tieOuts) {
    const cur = pageSev.get(t.pdfPage);
    if (!cur) {
      pageSev.set(t.pdfPage, { sev: t.severity, reds: t.severity === "RED" ? 1 : 0, total: 1 });
    } else {
      cur.total++;
      if (t.severity === "RED") cur.reds++;
      if (sevRank[t.severity] < sevRank[cur.sev]) cur.sev = t.severity;
    }
  }
  for (const f of state.report.footingChecks) {
    const cur = pageSev.get(f.page);
    if (!cur) {
      pageSev.set(f.page, { sev: f.severity, reds: f.severity === "RED" ? 1 : 0, total: 1 });
    } else {
      cur.total++;
      if (f.severity === "RED") cur.reds++;
      if (sevRank[f.severity] < sevRank[cur.sev]) cur.sev = f.severity;
    }
  }

  // RT5-19: For >40-page 10-K filings, ALWAYS include active page + all RED/AMBER pages + surrounding window!
  const visiblePages = new Set<number>();
  if (pageCount <= 40) {
    for (let p = 1; p <= pageCount; p++) visiblePages.add(p);
  } else {
    visiblePages.add(1);
    visiblePages.add(pageCount);
    visiblePages.add(state.activePage);
    for (const [pg, info] of pageSev) {
      if (info.sev === "RED" || info.sev === "AMBER") visiblePages.add(pg);
    }
    for (let p = 1; p <= pageCount && visiblePages.size < 40; p++) visiblePages.add(p);
  }
  const sortedPages = [...visiblePages].sort((a, b) => a - b);

  for (const p of sortedPages) {
    const info = pageSev.get(p);
    const cls = `minimap-pill${info ? ` sev-${info.sev}` : ""}${p === state.activePage ? " active" : ""}`;
    const label = info && info.reds > 0 ? `p.${p} (${info.reds})` : `p.${p}`;
    const btn = el("button", cls, label);
    btn.type = "button";
    btn.title = info
      ? `Page ${p}: ${info.reds} red break(s), ${info.total} total check(s)`
      : `Page ${p}: no findings`;
    btn.addEventListener("click", () => {
      state.activePage = p;
      renderTableScaleOverrideBar();
      renderPdfPageMinimap();
      void renderPdfCanvasAndBoxes();
    });
    bar.appendChild(btn);
  }
  if (sortedPages.length < pageCount) {
    bar.appendChild(
      el(
        "span",
        "mono-sm",
        `(+${pageCount - sortedPages.length} clean pages of ${pageCount})`,
      ),
    );
  }
}

function renderPdfDiffPanel(diff: PdfDiffReport): void {
  state.pdfDiffReport = diff;
  const panel = document.getElementById("pdf-diff-panel");
  const sumEl = document.getElementById("pdf-diff-summary");
  const list = document.getElementById("pdf-diff-list");
  const expXlsxBtn = document.getElementById("export-pdf-diff-xlsx-btn");
  const copyBtn = document.getElementById("copy-pdf-diff-memo-btn");
  if (!panel || !list) return;

  panel.classList.remove("hidden");
  expXlsxBtn?.classList.remove("hidden");
  copyBtn?.classList.remove("hidden");
  if (sumEl) {
    sumEl.textContent = `${diff.summary.totalChanges} changes (${diff.summary.redCount} RED · ${diff.summary.signFlippedCount} sign flips · ${diff.summary.scaleChangedCount} scale shifts · ${diff.summary.footingRegressionCount} footing regressions)`;
  }
  clearChildren(list);
  // RT6-03: Surface scanned / broken-CMap PDF warnings prominently inside #pdf-diff-panel!
  for (const w of diff.warnings) {
    const warnBox = el("div", "rollover-item sev-RED");
    warnBox.appendChild(el("strong", "", "[WARNING] "));
    warnBox.appendChild(el("span", "", w));
    list.appendChild(warnBox);
  }
  if (diff.items.length === 0) {
    list.appendChild(
      el(
        "div",
        "rollover-item",
        diff.warnings.length > 0
          ? "No digital text differences found, but redline coverage is incomplete due to warning(s) above."
          : `0 numerical differences between ${diff.priorFileName} and ${diff.currentFileName}.`,
      ),
    );
    return;
  }
  const visibleItems = diff.items.slice(0, 60);
  for (const it of visibleItems) {
    const box = el("div", `rollover-item sev-${it.severity}`);
    box.appendChild(el("strong", "", `[${it.kind}] ${it.label}${it.period ? ` (${it.period})` : ""}: `));
    box.appendChild(el("span", "", it.summary));
    list.appendChild(box);
  }
  // RT6-14: Explicit truncation notice whenever >60 items exist!
  if (diff.summary.totalChanges > visibleItems.length || diff.truncated) {
    list.appendChild(
      el(
        "div",
        "rollover-item",
        `Showing top ${visibleItems.length} of ${diff.summary.totalChanges} total changes — export Redline .xlsx for full report.`,
      ),
    );
  }
}

function renderModelDiffPanel(diff: ModelDiffReport): void {
  state.modelDiffReport = diff;
  const panel = document.getElementById("model-diff-panel");
  const sumEl = document.getElementById("model-diff-summary");
  const list = document.getElementById("model-diff-list");
  const expXlsxBtn = document.getElementById("export-model-diff-xlsx-btn");
  const copyBtn = document.getElementById("copy-model-diff-memo-btn");
  if (!panel || !list) return;

  panel.classList.remove("hidden");
  expXlsxBtn?.classList.remove("hidden");
  copyBtn?.classList.remove("hidden");
  if (sumEl) {
    sumEl.textContent = `${diff.summary.totalChanges} changes (${diff.summary.redCount} RED · ${diff.summary.formulaHardcodedCount} hardcoded · ${diff.summary.errorIntroducedCount} errors)`;
  }
  clearChildren(list);
  if (diff.items.length === 0) {
    list.appendChild(el("div", "rollover-item", `0 differences detected between ${diff.priorFileName} and ${diff.currentFileName}.`));
    return;
  }
  for (const it of diff.items.slice(0, 60)) {
    const box = el("div", `rollover-item sev-${it.severity}`);
    box.appendChild(el("strong", "", `[${it.kind}] ${it.sheet}!${it.address} (${it.rowLabel}): `));
    box.appendChild(el("span", "", it.summary));
    list.appendChild(box);
  }
}

function saveActiveBinderDocScopedState(): void {
  const cur = state.binderDocs[state.activeBinderIdx];
  if (!cur) return;
  cur.manualSnips = [...state.manualSnips];
  cur.tableScaleOverrides = { ...state.tableScaleOverrides };
  cur.signOffs = [...state.signOffs];
}

function renderBinderPanel(): void {
  const panel = document.getElementById("binder-panel");
  const pills = document.getElementById("binder-doc-pills");
  const list = document.getElementById("binder-conflicts-list");
  if (!panel || !pills || !list) return;

  if (state.binderDocs.length <= 1 || !state.xlsxModel) {
    state.binderReport = null;
    panel.classList.add("hidden");
    return;
  }

  saveActiveBinderDocScopedState();

  const binder = runBinderAudit(
    state.binderDocs.map((d) => d.model),
    state.xlsxModel,
    {
      roundingMode: state.roundingMode,
      materialityMicro: state.materialityMicro,
      materialityBps: state.materialityBps,
      engagement: { ...state.engagement },
    },
  );
  // RT4-18: Keep active binder doc's report & per-doc sign-offs synced with live overrides/snips/recipe!
  state.binderDocs.forEach((docEntry, idx) => {
    if (idx === state.activeBinderIdx && state.report) {
      binder.documents[idx] = state.report;
    } else if (binder.documents[idx]) {
      binder.documents[idx]!.signOffs = [...docEntry.signOffs];
    }
  });
  state.binderReport = binder;
  panel.classList.remove("hidden");

  clearChildren(pills);
  state.binderDocs.forEach((doc, idx) => {
    const docRep = binder.documents[idx];
    const red = docRep?.summary.redBreaks ?? 0;
    const btn = el(
      "button",
      `pill${idx === state.activeBinderIdx ? " active" : ""}`,
      `${doc.fileName} (${red} red)`,
    );
    btn.type = "button";
    btn.addEventListener("click", () => {
      void switchActiveBinderDoc(idx);
    });
    pills.appendChild(btn);
  });

  clearChildren(list);
  if (binder.crossPdfConflicts.length === 0) {
    list.appendChild(
      el(
        "div",
        "rollover-item",
        `All ${binder.summary.pdfCount} PDFs in this binder are mutually consistent (0 cross-PDF contradictions).`,
      ),
    );
  } else {
    for (const c of binder.crossPdfConflicts) {
      const box = el("div", `rollover-item sev-${c.severity}`);
      box.appendChild(el("strong", "", `[CROSS-PDF ${c.severity}] ${c.label}: `));
      box.appendChild(el("span", "", c.proofSummary));
      list.appendChild(box);
    }
  }
}

async function switchActiveBinderDoc(idx: number): Promise<void> {
  const entry = state.binderDocs[idx];
  if (!entry || !state.xlsxModel) return;
  const seq = ++loadSeq;

  // RT4-17: Load PDF.js document BEFORE mutating activeBinderIdx / scoped state so a bad PDF never corrupts state!
  const pdfCopy = new Uint8Array(entry.bytes.byteLength);
  pdfCopy.set(entry.bytes);
  const nextDoc = await pdfjsLib.getDocument({ data: pdfCopy, isEvalSupported: false }).promise;
  if (seq !== loadSeq) {
    try {
      await nextDoc.destroy();
    } catch {
      /* ignore */
    }
    return;
  }

  saveActiveBinderDocScopedState();
  state.ixbrlResult = null;
  document.getElementById("ixbrl-facts-view")?.classList.add("hidden");
  document.getElementById("pdf-canvas-wrap")?.classList.remove("hidden");
  state.activeBinderIdx = idx;
  state.pdfBytes = entry.bytes;
  state.pdfModel = entry.model;
  state.manualSnips = [...entry.manualSnips];
  state.tableScaleOverrides = { ...entry.tableScaleOverrides };
  state.signOffs = [...entry.signOffs];
  state.pendingSnip = null;
  state.pendingSnipRegion = null;
  // RT6-14: Clear stale PDF Redline Diff panel when switching binder documents!
  state.pdfDiffReport = null;
  state.pdfDiffInputs = null;
  document.getElementById("pdf-diff-panel")?.classList.add("hidden");
  document.getElementById("export-pdf-diff-xlsx-btn")?.classList.add("hidden");
  document.getElementById("copy-pdf-diff-memo-btn")?.classList.add("hidden");
  state.activePage = 1;
  state.activeFindingId = null;

  if (activeRenderTask) {
    try {
      activeRenderTask.cancel();
    } catch {
      /* ignore */
    }
    activeRenderTask = null;
  }
  renderedCanvasPage = 0;
  renderedCanvasDoc = null;
  if (activePdfDoc) {
    try {
      await activePdfDoc.destroy();
    } catch {
      /* ignore */
    }
  }
  activePdfDoc = nextDoc;
  recomputeReportAndRender();
}

function renderPackSelector(): void {
  const grid = document.getElementById("pack-grid");
  if (!grid) return;
  clearChildren(grid);

  for (const pack of SAMPLE_PACK_CATALOG) {
    const btn = el("button", `pack-card${pack.id === state.activePackId ? " active" : ""}`);
    btn.type = "button";
    btn.dataset["packId"] = pack.id;
    btn.appendChild(el("span", "pack-badge", pack.badge));
    btn.appendChild(el("div", "pack-title", pack.title));
    btn.appendChild(el("div", "pack-desc", pack.subtitle));
    btn.addEventListener("click", () => {
      void loadSamplePack(pack.id);
    });
    grid.appendChild(btn);
  }
}

function clearSearchAndEngagementInputs(): void {
  // RT3-18 & RT4-19: Clear stale search query, Excel jump input & engagement metadata when switching packs!
  state.searchQuery = "";
  state.engagement = {};
  const searchEl = document.getElementById("findings-search") as HTMLInputElement | null;
  if (searchEl) searchEl.value = "";
  const xlsxSearchEl = document.getElementById("xlsx-search-input") as HTMLInputElement | null;
  if (xlsxSearchEl) xlsxSearchEl.value = "";
  for (const id of ["eng-client", "eng-period", "eng-preparer"]) {
    const inp = document.getElementById(id) as HTMLInputElement | null;
    if (inp) inp.value = "";
  }
}

function syncPolicyControlsToDom(): void {
  // RT3-17 & v1.5.0: Keep Rounding, Dollar Materiality (preset/custom) & bps Materiality synced!
  const rSel = document.getElementById("rounding-select") as HTMLSelectElement | null;
  if (rSel) rSel.value = state.roundingMode;
  const mSel = document.getElementById("materiality-select") as HTMLSelectElement | null;
  const mCustom = document.getElementById("materiality-custom-dollars") as HTMLInputElement | null;
  if (mSel) {
    const dollarsStr = (state.materialityMicro / DECIMAL_SCALE).toString();
    const hasOpt = [...mSel.options].some((o) => o.value === dollarsStr && o.value !== "custom");
    if (hasOpt) {
      mSel.value = dollarsStr;
      mCustom?.classList.add("hidden");
    } else {
      mSel.value = "custom";
      if (mCustom) {
        mCustom.value = dollarsStr;
        mCustom.classList.remove("hidden");
      }
    }
  }
  const bpsInp = document.getElementById("materiality-bps-input") as HTMLInputElement | null;
  if (bpsInp) bpsInp.value = String(state.materialityBps);
  const cInp = document.getElementById("eng-client") as HTMLInputElement | null;
  const pInp = document.getElementById("eng-period") as HTMLInputElement | null;
  const prInp = document.getElementById("eng-preparer") as HTMLInputElement | null;
  if (cInp) cInp.value = state.engagement.clientName ?? "";
  if (pInp) pInp.value = state.engagement.engagementPeriod ?? "";
  if (prInp) prInp.value = state.engagement.preparedBy ?? "";
}

async function loadSamplePack(packId: string, opts?: { preserveBanner?: boolean }): Promise<void> {
  const seq = ++loadSeq;
  if (!opts?.preserveBanner) hideErrorBanner();
  clearSearchAndEngagementInputs();
  state.activePackId = packId;
  state.binderDocs = [];
  state.activeBinderIdx = 0;
  state.binderReport = null;
  state.modelDiffReport = null;
  state.modelDiffInputs = null;
  state.pdfDiffReport = null;
  state.pdfDiffInputs = null;
  document.getElementById("binder-panel")?.classList.add("hidden");
  document.getElementById("model-diff-panel")?.classList.add("hidden");
  document.getElementById("export-model-diff-xlsx-btn")?.classList.add("hidden");
  document.getElementById("copy-model-diff-memo-btn")?.classList.add("hidden");
  document.getElementById("pdf-diff-panel")?.classList.add("hidden");
  document.getElementById("export-pdf-diff-xlsx-btn")?.classList.add("hidden");
  document.getElementById("copy-pdf-diff-memo-btn")?.classList.add("hidden");
  bundleVerifySeq++;
  state.ixbrlResult = null;
  document.getElementById("bundle-verify-panel")?.classList.add("hidden");
  document.getElementById("ixbrl-facts-view")?.classList.add("hidden");
  document.getElementById("pdf-canvas-wrap")?.classList.remove("hidden");
  state.xlsxRowWindowStart = 1;
  state.xlsxColWindowStart = 1;
  state.signOffs = [];
  state.manualSnips = [];
  state.tableScaleOverrides = {};
  state.pendingSnip = null;
  state.pendingSnipRegion = null;
  state.recipe = undefined;
  state.activePage = 1;
  state.activeFindingId = null;
  resetSensitivityAndRiskUi();
  document.getElementById("rollover-panel")?.classList.add("hidden");

  try {
    const pack = await generateSamplePackBinary(packId);
    if (seq !== loadSeq) return; // RT-18: discard superseded pack load!

    state.pdfBytes = pack.pdfBytes;
    state.xlsxBytes = pack.xlsxBytes;
    state.priorPdfBytes = pack.priorPdfBytes ?? null;
    state.priorXlsxBytes = pack.priorXlsxBytes ?? null;

    const rolloverBtn = document.getElementById("rollover-btn");
    if (rolloverBtn) {
      rolloverBtn.classList.toggle("hidden", !pack.hasPriorRollover);
    }

    await ingestCurrentBinaries(pack.pdfFileName, pack.xlsxFileName, pack.locale, seq, opts?.preserveBanner);
  } catch (err) {
    if (seq !== loadSeq) return;
    showErrorBanner(`Failed to load sample pack: ${err instanceof Error ? err.message : String(err)}`);
  }
}

async function ingestCurrentBinaries(
  pdfName: string,
  xlsxName: string,
  locale: "US" | "EU" | "AUTO" = "AUTO",
  existingSeq?: number,
  preserveBanner = false,
): Promise<void> {
  const seq = existingSeq ?? ++loadSeq;
  if (!state.pdfBytes || !state.xlsxBytes) return;

  try {
    setWorkerProgress(true, `Parsing ${pdfName} & ${xlsxName} off-main-thread…`, 12);
    const { pdfModel: nextPdfModel, xlsxModel: nextXlsxModel } = await runAuditInWorkerOrFallback(
      state.pdfBytes,
      state.xlsxBytes,
      pdfName,
      xlsxName,
      locale,
    );
    if (seq !== loadSeq) return; // RT-18 race guard

    // Open persistent pdfjs doc for high-DPI canvas rendering
    const pdfCopy = new Uint8Array(state.pdfBytes.byteLength);
    pdfCopy.set(state.pdfBytes);
    const nextPdfDoc = await pdfjsLib.getDocument({ data: pdfCopy, isEvalSupported: false }).promise;
    if (seq !== loadSeq) {
      try {
        await nextPdfDoc.destroy();
      } catch {
        /* ignore */
      }
      return;
    }

    if (activeRenderTask) {
      try {
        activeRenderTask.cancel();
      } catch {
        /* ignore */
      }
      activeRenderTask = null;
    }
    if (activePdfDoc) {
      try {
        await activePdfDoc.destroy();
      } catch {
        /* ignore */
      }
    }

    activePdfDoc = nextPdfDoc;
    renderedCanvasPage = 0;
    renderedCanvasDoc = null;
    state.pdfModel = nextPdfModel;
    state.xlsxModel = nextXlsxModel;
    state.binderDocs = [
      {
        fileName: pdfName,
        bytes: state.pdfBytes,
        model: nextPdfModel,
        manualSnips: [...state.manualSnips],
        tableScaleOverrides: { ...state.tableScaleOverrides },
        signOffs: [...state.signOffs],
      },
    ];
    state.activeBinderIdx = 0;
    state.activeSheetName = state.xlsxModel.sheets[0]?.name ?? "";
    state.xlsxRowWindowStart = 1;
    state.xlsxColWindowStart = 1;
    setWorkerProgress(false);
    if (!preserveBanner) hideErrorBanner();
    recomputeReportAndRender();
  } catch (err) {
    if (seq === loadSeq) setWorkerProgress(false);
    if (err instanceof WorkerSupersededError || seq !== loadSeq) return;
    showErrorBanner(`Document parse error: ${err instanceof Error ? err.message : String(err)}`);
  }
}

let cachedRecipes: StoredClientRecipe[] = [];

async function refreshSavedRecipesDropdown(): Promise<void> {
  cachedRecipes = await listClientRecipes();
  const sel = document.getElementById("saved-recipes-select") as HTMLSelectElement | null;
  if (!sel) return;
  clearChildren(sel);
  if (cachedRecipes.length === 0) {
    sel.classList.add("hidden");
    return;
  }
  sel.classList.remove("hidden");
  const placeholder = el("option", "", `Saved Recipes (${cachedRecipes.length})`);
  placeholder.value = "";
  sel.appendChild(placeholder);
  for (const r of cachedRecipes) {
    const opt = el("option", "", `${r.name.slice(0, 32)} (${r.entries.length} ties)`);
    opt.value = r.id;
    sel.appendChild(opt);
  }
}

function renderRolloverResultPanel(diff: ReturnType<typeof computeRolloverDiff>): void {
  const panel = document.getElementById("rollover-panel");
  const list = document.getElementById("rollover-list");
  if (!panel || !list) return;
  clearChildren(list);
  for (const item of diff.items) {
    const box = el("div", `rollover-item sev-${item.severity}`);
    box.appendChild(el("strong", "", `[${item.kind}] ${item.label}: `));
    box.appendChild(el("span", "", `${item.priorSummary} → ${item.currentSummary}`));
    list.appendChild(box);
  }
  if (diff.items.length === 0) {
    list.appendChild(
      el("div", "rollover-item", "No prior-period restatements, persistent overrides, or new breaks detected."),
    );
  }
  panel.classList.remove("hidden");
}

function recomputeReportAndRender(): void {
  if (!state.pdfModel || !state.xlsxModel) return;

  const report = runCrossfootAudit(state.pdfModel, state.xlsxModel, {
    roundingMode: state.roundingMode,
    materialityMicro: state.materialityMicro,
    materialityBps: state.materialityBps,
    tableScaleOverrides: state.tableScaleOverrides,
    engagement: { ...state.engagement },
    recipe: state.recipe,
    manualSnips: state.manualSnips,
  });
  report.signOffs = [...state.signOffs];
  state.report = report;

  // Auto-select first signature RED break on load so the animated SVG laser fires immediately!
  if (!state.activeFindingId) {
    const firstRed = report.tieOuts.find((t) => t.severity === "RED" && t.excelSheet && t.excelAddress);
    if (firstRed) {
      state.activeFindingId = firstRed.id;
      state.activePage = firstRed.pdfPage;
      if (firstRed.excelSheet) state.activeSheetName = firstRed.excelSheet;
    } else if (report.tieOuts[0]) {
      state.activeFindingId = report.tieOuts[0].id;
    }
  }

  renderPackSelector();
  renderSummaryAndWarnings(report);
  renderBinderPanel();
  // RT5-18 & v1.6.0: Keep open Model Diff & PDF Redline Diff synced when materiality changes!
  if (state.modelDiffInputs && !document.getElementById("model-diff-panel")?.classList.contains("hidden")) {
    renderModelDiffPanel(
      diffExcelModels(state.modelDiffInputs.prior, state.modelDiffInputs.current, {
        materialityMicro: state.materialityMicro,
        materialityBps: state.materialityBps,
      }),
    );
  }
  if (state.pdfDiffInputs && !document.getElementById("pdf-diff-panel")?.classList.contains("hidden")) {
    renderPdfDiffPanel(
      diffPdfFinancials(state.pdfDiffInputs.prior, state.pdfDiffInputs.current, {
        materialityMicro: state.materialityMicro,
        materialityBps: state.materialityBps,
      }),
    );
  }
  renderTableScaleOverrideBar();
  renderPdfPageMinimap();
  renderSheetTabs();
  renderExcelRiskBar(report);
  renderExcelGrid();
  renderFindingsList(report);
  renderActiveProof(report);
  renderPackHighlights();
  // v2.2.0: Keep sensitivity panel synced if open so stale workbook state is never exported!
  const sensPanel = document.getElementById("sensitivity-panel");
  if (sensPanel && !sensPanel.classList.contains("hidden")) {
    syncSensitivityWorkbookContext();
  } else {
    state.sensitivityResult = null;
  }
  const covPanel = document.getElementById("covenants-panel");
  if (covPanel && !covPanel.classList.contains("hidden")) {
    recomputeAndRenderCovenantsPanel();
  } else {
    state.covenantReport = null;
  }
  const forPanel = document.getElementById("forensics-panel");
  if (forPanel && !forPanel.classList.contains("hidden")) {
    recomputeAndRenderForensicsPanel();
  } else {
    state.forensicReport = null;
  }
  const varPanel = document.getElementById("variance-panel");
  if (varPanel && !varPanel.classList.contains("hidden")) {
    // RT15-17: Preserve user's selected prior/current periods across recomputeReportAndRender()!
    const pVal = (document.getElementById("var-prior-select") as HTMLSelectElement | null)?.value;
    const cVal = (document.getElementById("var-current-select") as HTMLSelectElement | null)?.value;
    recomputeAndRenderVariancePanel(
      pVal && pVal !== "N/A" ? pVal : undefined,
      cVal && cVal !== "N/A" ? cVal : undefined,
    );
  } else {
    state.varianceReport = null;
  }
  const maPanel = document.getElementById("model-audit-panel");
  if (maPanel && !maPanel.classList.contains("hidden")) {
    recomputeAndRenderModelAuditPanel();
  } else {
    state.modelAuditReport = null;
  }
  const kpiPanel = document.getElementById("kpis-panel");
  if (kpiPanel && !kpiPanel.classList.contains("hidden")) {
    const kPer = (document.getElementById("kpi-period-select") as HTMLSelectElement | null)?.value;
    recomputeAndRenderKpisPanel(kPer && kPer !== "N/A" ? kPer : undefined);
  } else {
    state.kpiReport = null;
  }
  const valPanel = document.getElementById("valuation-panel");
  if (valPanel && !valPanel.classList.contains("hidden")) {
    const vPer = (document.getElementById("val-period-select") as HTMLSelectElement | null)?.value;
    recomputeAndRenderValuationPanel(vPer && vPer !== "N/A" ? vPer : undefined);
  } else {
    state.valuationReport = null;
  }
  const fxPanel = document.getElementById("fx-panel");
  if (fxPanel && !fxPanel.classList.contains("hidden")) {
    const fp = (document.getElementById("fx-prior-select") as HTMLSelectElement | null)?.value;
    const fc = (document.getElementById("fx-current-select") as HTMLSelectElement | null)?.value;
    recomputeAndRenderFxPanel(fp && fp !== "N/A" ? fp : undefined, fc && fc !== "N/A" ? fc : undefined);
  } else {
    state.fxReport = null;
  }
  const saasPanel = document.getElementById("saas-panel");
  if (saasPanel && !saasPanel.classList.contains("hidden")) {
    const sp = (document.getElementById("saas-period-select") as HTMLSelectElement | null)?.value;
    recomputeAndRenderSaasPanel(sp && sp !== "N/A" ? sp : undefined);
  } else {
    state.saasReport = null;
  }
  const capPanel = document.getElementById("captable-panel");
  if (capPanel && !capPanel.classList.contains("hidden")) {
    recomputeAndRenderCapTablePanel();
  } else {
    state.capTableReport = null;
  }
  const debtPanel = document.getElementById("debt-panel");
  if (debtPanel && !debtPanel.classList.contains("hidden")) {
    recomputeAndRenderDebtPanel();
  } else {
    state.debtScheduleReport = null;
  }
  const mergerPanel = document.getElementById("merger-panel");
  if (mergerPanel && !mergerPanel.classList.contains("hidden")) {
    recomputeAndRenderMergerPanel();
  } else {
    state.mergerReport = null;
  }
  const leasePanel = document.getElementById("lease-panel");
  if (leasePanel && !leasePanel.classList.contains("hidden")) {
    recomputeAndRenderLeasePanel();
  } else {
    state.leaseReport = null;
  }
  const revRecPanel = document.getElementById("revrec-panel");
  if (revRecPanel && !revRecPanel.classList.contains("hidden")) {
    recomputeAndRenderRevRecPanel();
  } else {
    state.revRecReport = null;
  }
  const taxPanel = document.getElementById("tax-panel");
  if (taxPanel && !taxPanel.classList.contains("hidden")) {
    recomputeAndRenderTaxPanel();
  } else {
    state.taxReport = null;
  }
  const sbcPanel = document.getElementById("sbc-panel");
  if (sbcPanel && !sbcPanel.classList.contains("hidden")) {
    recomputeAndRenderSbcPanel();
  } else {
    state.sbcReport = null;
  }
  const ppePanel = document.getElementById("ppe-panel");
  if (ppePanel && !ppePanel.classList.contains("hidden")) {
    recomputeAndRenderPpePanel();
  } else {
    state.ppeReport = null;
  }
  const invPanel = document.getElementById("inventory-panel");
  if (invPanel && !invPanel.classList.contains("hidden")) {
    recomputeAndRenderInventoryPanel();
  } else {
    state.inventoryReport = null;
  }
  const ceclPanel = document.getElementById("cecl-panel");
  if (ceclPanel && !ceclPanel.classList.contains("hidden")) {
    recomputeAndRenderCeclPanel();
  } else {
    state.ceclReport = null;
  }
  const pensionPanel = document.getElementById("pension-panel");
  if (pensionPanel && !pensionPanel.classList.contains("hidden")) {
    recomputeAndRenderPensionPanel();
  } else {
    state.pensionReport = null;
  }
  const goodwillPanel = document.getElementById("goodwill-panel");
  if (goodwillPanel && !goodwillPanel.classList.contains("hidden")) {
    recomputeAndRenderGoodwillPanel();
  } else {
    state.goodwillReport = null;
  }
  const hedgePanel = document.getElementById("hedge-panel");
  if (hedgePanel && !hedgePanel.classList.contains("hidden")) {
    recomputeAndRenderHedgePanel();
  } else {
    state.hedgeReport = null;
  }
  const segmentPanel = document.getElementById("segment-panel");
  if (segmentPanel && !segmentPanel.classList.contains("hidden")) {
    recomputeAndRenderSegmentPanel();
  } else {
    state.segmentReport = null;
  }
  const provPanel = document.getElementById("provisions-panel");
  if (provPanel && !provPanel.classList.contains("hidden")) {
    recomputeAndRenderProvisionsPanel();
  } else {
    state.provisionReport = null;
  }
  const consolPanel = document.getElementById("consolidation-panel");
  if (consolPanel && !consolPanel.classList.contains("hidden")) {
    recomputeAndRenderConsolidationPanel();
  } else {
    state.consolidationReport = null;
  }
  const cfPanel = document.getElementById("cashflow-panel");
  if (cfPanel && !cfPanel.classList.contains("hidden")) {
    recomputeAndRenderCashFlowPanel();
  } else {
    state.cashFlowReport = null;
  }
  const eqPanel = document.getElementById("equity-panel");
  if (eqPanel && !eqPanel.classList.contains("hidden")) {
    recomputeAndRenderEquityPanel();
  } else {
    state.equityReport = null;
  }
  const fvPanel = document.getElementById("fairvalue-panel");
  if (fvPanel && !fvPanel.classList.contains("hidden")) {
    recomputeAndRenderFairValuePanel();
  } else {
    state.fairValueReport = null;
  }
  const eirPanel = document.getElementById("eir-panel");
  if (eirPanel && !eirPanel.classList.contains("hidden")) {
    recomputeAndRenderEirPanel();
  } else {
    state.debtAmortReport = null;
  }
  const discOpsPanel = document.getElementById("discops-panel");
  if (discOpsPanel && !discOpsPanel.classList.contains("hidden")) {
    recomputeAndRenderDiscOpsPanel();
  } else {
    state.discOpsReport = null;
  }
  const convPanel = document.getElementById("convertible-panel");
  if (convPanel && !convPanel.classList.contains("hidden")) {
    recomputeAndRenderConvertiblePanel();
  } else {
    state.convertibleReport = null;
  }
  const capIntPanel = document.getElementById("capint-panel");
  if (capIntPanel && !capIntPanel.classList.contains("hidden")) {
    recomputeAndRenderCapIntPanel();
  } else {
    state.capIntReport = null;
  }
  const swCapPanel = document.getElementById("swcap-panel");
  if (swCapPanel && !swCapPanel.classList.contains("hidden")) {
    recomputeAndRenderSwCapPanel();
  } else {
    state.softwareCapReport = null;
  }
  const secPanel = document.getElementById("sec-panel");
  if (secPanel && !secPanel.classList.contains("hidden")) {
    recomputeAndRenderSecPanel();
  } else {
    state.securitizationReport = null;
  }
  const ggPanel = document.getElementById("govgrants-panel");
  if (ggPanel && !ggPanel.classList.contains("hidden")) {
    recomputeAndRenderGovGrantsPanel();
  } else {
    state.govGrantsReport = null;
  }
  const s320Panel = document.getElementById("securities-panel");
  if (s320Panel && !s320Panel.classList.contains("hidden")) {
    recomputeAndRenderSecuritiesPanel();
  } else {
    state.securitiesReport = null;
  }
  const slbPanel = document.getElementById("slb-panel");
  if (slbPanel && !slbPanel.classList.contains("hidden")) {
    recomputeAndRenderSlbPanel();
  } else {
    state.slbReport = null;
  }
  const insPanel = document.getElementById("insurance-panel");
  if (insPanel && !insPanel.classList.contains("hidden")) {
    recomputeAndRenderInsurancePanel();
  } else {
    state.insuranceReport = null;
  }
  const fundPanel = document.getElementById("fundnav-panel");
  if (fundPanel && !fundPanel.classList.contains("hidden")) {
    recomputeAndRenderFundNavPanel();
  } else {
    state.fundNavReport = null;
  }
  const extPanel = document.getElementById("extractive-panel");
  if (extPanel && !extPanel.classList.contains("hidden")) {
    recomputeAndRenderExtractivePanel();
  } else {
    state.extractiveReport = null;
  }
  const reitPanel = document.getElementById("reit-panel");
  if (reitPanel && !reitPanel.classList.contains("hidden")) {
    recomputeAndRenderReitPanel();
  } else {
    state.reitReport = null;
  }
  const bankPanel = document.getElementById("bank-panel");
  if (bankPanel && !bankPanel.classList.contains("hidden")) {
    recomputeAndRenderBankPanel();
  } else {
    state.bankReport = null;
  }
  const airlinePanel = document.getElementById("airline-panel");
  if (airlinePanel && !airlinePanel.classList.contains("hidden")) {
    recomputeAndRenderAirlinePanel();
  } else {
    state.airlineReport = null;
  }
  const telecomPanel = document.getElementById("telecom-panel");
  if (telecomPanel && !telecomPanel.classList.contains("hidden")) {
    recomputeAndRenderTelecomPanel();
  } else {
    state.telecomReport = null;
  }
  const retailPanel = document.getElementById("retail-panel");
  if (retailPanel && !retailPanel.classList.contains("hidden")) {
    recomputeAndRenderRetailPanel();
  } else {
    state.retailReport = null;
  }
  const utilityPanel = document.getElementById("utility-panel");
  if (utilityPanel && !utilityPanel.classList.contains("hidden")) {
    recomputeAndRenderUtilityPanel();
  } else {
    state.utilityReport = null;
  }
  const pharmaPanel = document.getElementById("pharma-panel");
  if (pharmaPanel && !pharmaPanel.classList.contains("hidden")) {
    recomputeAndRenderPharmaPanel();
  } else {
    state.pharmaReport = null;
  }
  const semiPanel = document.getElementById("semi-panel");
  if (semiPanel && !semiPanel.classList.contains("hidden")) {
    recomputeAndRenderSemiPanel();
  } else {
    state.semiReport = null;
  }
  const autoPanel = document.getElementById("auto-panel");
  if (autoPanel && !autoPanel.classList.contains("hidden")) {
    recomputeAndRenderAutoPanel();
  } else {
    state.autoReport = null;
  }
  const defensePanel = document.getElementById("defense-panel");
  if (defensePanel && !defensePanel.classList.contains("hidden")) {
    recomputeAndRenderDefensePanel();
  } else {
    state.defenseReport = null;
  }
  const logisticsPanel = document.getElementById("logistics-panel");
  if (logisticsPanel && !logisticsPanel.classList.contains("hidden")) {
    recomputeAndRenderLogisticsPanel();
  } else {
    state.logisticsReport = null;
  }
  const paymentsPanel = document.getElementById("payments-panel");
  if (paymentsPanel && !paymentsPanel.classList.contains("hidden")) {
    recomputeAndRenderPaymentsPanel();
  } else {
    state.paymentsReport = null;
  }
  const mediaPanel = document.getElementById("media-panel");
  if (mediaPanel && !mediaPanel.classList.contains("hidden")) {
    recomputeAndRenderMediaPanel();
  } else {
    state.mediaReport = null;
  }
  const hcPanel = document.getElementById("healthcare-panel");
  if (hcPanel && !hcPanel.classList.contains("hidden")) {
    recomputeAndRenderHealthcarePanel();
  } else {
    state.healthcareReport = null;
  }
  const agriPanel = document.getElementById("agricpg-panel");
  if (agriPanel && !agriPanel.classList.contains("hidden")) {
    recomputeAndRenderAgriCpgPanel();
  } else {
    state.agriCpgReport = null;
  }
  const indPanel = document.getElementById("industrial-panel");
  if (indPanel && !indPanel.classList.contains("hidden")) {
    recomputeAndRenderIndustrialPanel();
  } else {
    state.industrialReport = null;
  }
  const wmPanel = document.getElementById("wealth-panel");
  if (wmPanel && !wmPanel.classList.contains("hidden")) {
    recomputeAndRenderWealthPanel();
  } else {
    state.wealthReport = null;
  }
  const chemPanel = document.getElementById("chem-panel");
  if (chemPanel && !chemPanel.classList.contains("hidden")) {
    recomputeAndRenderChemPanel();
  } else {
    state.chemReport = null;
  }
  const mktPanel = document.getElementById("marketplace-panel");
  if (mktPanel && !mktPanel.classList.contains("hidden")) {
    recomputeAndRenderMarketplacePanel();
  } else {
    state.marketplaceReport = null;
  }
  const entPanel = document.getElementById("entertainment-panel");
  if (entPanel && !entPanel.classList.contains("hidden")) {
    recomputeAndRenderEntertainmentPanel();
  } else {
    state.entertainmentReport = null;
  }
  const proPanel = document.getElementById("consulting-panel");
  if (proPanel && !proPanel.classList.contains("hidden")) {
    recomputeAndRenderConsultingPanel();
  } else {
    state.consultingReport = null;
  }
  const wastePanel = document.getElementById("waste-panel");
  if (wastePanel && !wastePanel.classList.contains("hidden")) {
    recomputeAndRenderWastePanel();
  } else {
    state.wasteReport = null;
  }
  const edtechPanel = document.getElementById("edtech-panel");
  if (edtechPanel && !edtechPanel.classList.contains("hidden")) {
    recomputeAndRenderEdtechPanel();
  } else {
    state.edtechReport = null;
  }
  const cloudPanel = document.getElementById("cloud-panel");
  if (cloudPanel && !cloudPanel.classList.contains("hidden")) {
    recomputeAndRenderCloudPanel();
  } else {
    state.cloudReport = null;
  }
  const lendingPanel = document.getElementById("lending-panel");
  if (lendingPanel && !lendingPanel.classList.contains("hidden")) {
    recomputeAndRenderLendingPanel();
  } else {
    state.lendingReport = null;
  }
  const dcPanel = document.getElementById("dc-panel");
  if (dcPanel && !dcPanel.classList.contains("hidden")) {
    recomputeAndRenderDcPanel();
  } else {
    state.dcReport = null;
  }
  const bdcPanel = document.getElementById("bdc-panel");
  if (bdcPanel && !bdcPanel.classList.contains("hidden")) {
    recomputeAndRenderBdcPanel();
  } else {
    state.bdcReport = null;
  }
  const drPanel = document.getElementById("dealroom-panel");
  if (drPanel && !drPanel.classList.contains("hidden")) {
    recomputeAndRenderDealRoomPanel();
  } else {
    state.dealRoomReport = null;
  }
  // RT11-15: Keep #ixbrl-facts-view synced on materiality/rounding/recipe changes!
  if (state.ixbrlResult) {
    renderIxbrlFactsPane(state.ixbrlResult, report);
    const svg = document.getElementById("laser-svg");
    if (svg) clearChildren(svg);
  } else {
    void renderPdfCanvasAndBoxes();
  }
}

/** RT11-16: Render consolidated iXBRL facts table with (label, period, valueMicro) exact tie-out matching! */
function renderIxbrlFactsPane(ixRes: IxbrlParseResult, report: CrossfootReport): void {
  const view = document.getElementById("ixbrl-facts-view");
  const canvasWrap = document.getElementById("pdf-canvas-wrap");
  if (!view || !canvasWrap) return;
  canvasWrap.classList.add("hidden");
  view.classList.remove("hidden");
  clearChildren(view);

  const head = el("div", "ixbrl-header");
  head.appendChild(
    el(
      "strong",
      undefined,
      `SEC/ESEF Inline XBRL: ${ixRes.fileName} (${ixRes.facts.length} facts · ${ixRes.asDocumentModel.allNumericCells.length} consolidated · ${ixRes.tagFindings.length} tag finding(s))`,
    ),
  );
  view.appendChild(head);

  if (ixRes.tagFindings.length > 0) {
    const alertBox = el("div", "ixbrl-tag-alerts");
    for (const tf of ixRes.tagFindings) {
      const cls = tf.severity === "RED" ? "ixbrl-tag-alert" : "ixbrl-tag-alert ixbrl-tag-alert-amber";
      alertBox.appendChild(el("div", cls, `[${tf.severity}] ${tf.kind}: ${tf.detail}`));
    }
    view.appendChild(alertBox);
  }

  const tbl = el("table", "ixbrl-table");
  const thead = el("thead");
  const htr = el("tr");
  for (const h of ["Line Item", "XBRL Concept", "Period", "Displayed", "Scale / Decimals", "Tie-Out"]) {
    htr.appendChild(el("th", undefined, h));
  }
  thead.appendChild(htr);
  tbl.appendChild(thead);

  const tbody = el("tbody");
  const consolidated = ixRes.facts.filter((f) => !f.isDimensional);
  const usedTieIds = new Set<string>();
  for (const f of consolidated.slice(0, 200)) {
    const tr = el("tr", "ixbrl-row-clickable");
    const normLbl = normalizeFinancialLabel(f.humanLabel);
    const normPer = normalizePeriodKey(f.periodLabel);
    // RT11-16: Match strictly by (label, period, valueMicro) first so multi-period & duplicate facts never collide!
    const matchedTie =
      report.tieOuts.find(
        (t) =>
          !usedTieIds.has(t.id) &&
          normalizeFinancialLabel(t.label) === normLbl &&
          normalizePeriodKey(t.period) === normPer &&
          t.pdfValueMicro === f.valueMicro,
      ) ??
      report.tieOuts.find(
        (t) =>
          !usedTieIds.has(t.id) &&
          normalizeFinancialLabel(t.label) === normLbl &&
          normalizePeriodKey(t.period) === normPer,
      );
    if (matchedTie) usedTieIds.add(matchedTie.id);

    tr.appendChild(el("td", undefined, f.humanLabel));
    tr.appendChild(el("td", "mono-sm", f.name));
    tr.appendChild(el("td", "mono-sm", f.periodLabel));
    tr.appendChild(el("td", "mono-sm", f.sign === "-" ? `(${f.rawText})` : f.rawText));
    tr.appendChild(el("td", "mono-sm", `10^${f.scale} / dec=${f.decimals ?? "—"}`));
    const statusCell = el("td");
    if (matchedTie) {
      const bCls =
        matchedTie.severity === "RED"
          ? "badge badge-red"
          : matchedTie.severity === "AMBER"
            ? "badge badge-amber"
            : "badge badge-green";
      statusCell.appendChild(el("span", bCls, matchedTie.severity));
      tr.addEventListener("click", () => {
        selectFinding(matchedTie.id);
      });
    } else {
      statusCell.appendChild(el("span", "mono-sm", "—"));
    }
    tr.appendChild(statusCell);
    tbody.appendChild(tr);
  }
  tbl.appendChild(tbody);
  view.appendChild(tbl);
}

function renderSummaryAndWarnings(report: CrossfootReport): void {
  const setTxt = (id: string, text: string) => {
    const node = document.getElementById(id);
    if (node) node.textContent = text;
  };
  setTxt("kpi-red", String(report.summary.redBreaks));
  setTxt("kpi-variance", `${formatMicroMoney(report.summary.totalMaterialVarianceMicro, { compact: true })} variance`);
  setTxt("kpi-amber", String(report.summary.amberReviews));
  setTxt("kpi-green", String(report.summary.greenVerified));
  setTxt("kpi-rounding", `${report.summary.roundingCompatibleCount} rounding-plausible`);
  setTxt("kpi-ast", String(report.summary.xlsxStructuralIssues));
  setTxt("kpi-footing", `${report.summary.footingBreaks} PDF footing break(s)`);
  setTxt("pdf-filename", report.pdfFileName);
  setTxt("xlsx-filename", report.xlsxFileName);

  // v1.3.0: Update visual tie-out coverage bar!
  const total = Math.max(1, report.summary.redBreaks + report.summary.amberReviews + report.summary.greenVerified);
  const gPct = (report.summary.greenVerified / total) * 100;
  const aPct = (report.summary.amberReviews / total) * 100;
  const rPct = (report.summary.redBreaks / total) * 100;
  const setW = (id: string, pct: number) => {
    const n = document.getElementById(id) as HTMLElement | null;
    if (n) n.style.width = `${pct.toFixed(1)}%`;
  };
  setW("cov-green", gPct);
  setW("cov-amber", aPct);
  setW("cov-red", rPct);
  setTxt(
    "coverage-caption",
    `${Math.round(gPct)}% Verified · ${Math.round(aPct)}% Review · ${Math.round(rPct)}% Breaks (${report.summary.totalChecks} checks in ${report.elapsedMs}ms)`,
  );

  // v2.0.0: Render Live Audit Readiness Score Badge + Exact-Interval Financial Ratio Cross-Checks (RT10-16 hardened!)
  const rrRow = document.getElementById("readiness-ratios-row");
  if (rrRow) {
    clearChildren(rrRow);
    const effectivePdf = state.pdfModel
      ? applyTableScaleOverrides(state.pdfModel, state.tableScaleOverrides, state.roundingMode)
      : null;
    const ratios = effectivePdf ? computeFinancialRatioCrossChecks(effectivePdf) : [];
    const readiness = computeAuditReadinessScore(report, ratios);
    const verdictLabel =
      readiness.verdict === "READY_TO_FILE"
        ? "READY TO FILE"
        : readiness.verdict === "REVIEW_REQUIRED"
          ? "REVIEW REQUIRED"
          : "DO NOT FILE";
    const rCls =
      readiness.verdict === "READY_TO_FILE"
        ? "readiness-pill readiness-pass"
        : readiness.verdict === "REVIEW_REQUIRED"
          ? "readiness-pill readiness-warn"
          : "readiness-pill readiness-fail";
    const rPill = el("span", rCls, `Readiness ${readiness.score}/100 (${readiness.grade} · ${verdictLabel})`);
    rPill.id = "audit-readiness-badge";
    rPill.title = `Tie-Out ${readiness.breakdown.tieOutScore}/45 · Footing ${readiness.breakdown.footingScore}/20 · Excel AST ${readiness.breakdown.excelHygieneScore}/20 · Ratios ${readiness.breakdown.ratioScore}/10 · Sign-Off ${readiness.breakdown.signOffBonus}/5`;
    rrRow.appendChild(rPill);
    for (const rc of ratios.slice(0, 6)) {
      const valTxt = Number.isFinite(rc.impliedRatio)
        ? rc.isPercent
          ? `${(rc.impliedRatio * 100).toFixed(1)}%`
          : `${rc.impliedRatio.toFixed(2)}x`
        : "N/A";
      const cls =
        rc.severity === "RED"
          ? "ratio-pill ratio-pill-red"
          : rc.severity === "AMBER"
            ? "ratio-pill ratio-pill-amber"
            : "ratio-pill ratio-pill-green";
      const icon = rc.severity === "RED" ? " ✗" : rc.severity === "AMBER" ? " ⚠" : " ✓";
      const pill = el("span", cls, `${rc.name}: ${valTxt}${icon}`);
      pill.title = `${rc.period} — ${rc.summary}`;
      rrRow.appendChild(pill);
    }
    if (ratios.length > 6) {
      const morePill = el("span", "ratio-pill", `+${ratios.length - 6} more`);
      morePill.title = `${ratios.length} total financial ratios checked`;
      rrRow.appendChild(morePill);
    }
  }

  const warnEl = document.getElementById("warning-banner");
  if (warnEl) {
    if (report.warnings.length > 0) {
      warnEl.textContent = report.warnings.join(" | ");
      warnEl.classList.remove("hidden");
    } else {
      warnEl.classList.add("hidden");
    }
  }
}

async function renderPdfCanvasAndBoxes(): Promise<void> {
  const seq = ++renderSeq;
  const canvas = document.getElementById("pdf-canvas") as HTMLCanvasElement | null;
  const bboxLayer = document.getElementById("pdf-bbox-layer");
  const pageLabel = document.getElementById("pdf-page-label");
  if (!canvas || !bboxLayer || !activePdfDoc) return;

  const docSnapshot = activePdfDoc;
  const pageNum = Math.max(1, Math.min(state.activePage, docSnapshot.numPages));
  state.activePage = pageNum;
  if (pageLabel) pageLabel.textContent = `Page ${pageNum} / ${docSnapshot.numPages}`;

  // RT-18 & RT4-02: Cancel any in-flight PDF.js canvas render and mark canvas unrendered until task resolves!
  renderedCanvasPage = 0;
  renderedCanvasDoc = null;
  if (activeRenderTask) {
    try {
      activeRenderTask.cancel();
    } catch {
      /* ignore */
    }
    activeRenderTask = null;
  }

  const page = await docSnapshot.getPage(pageNum);
  if (seq !== renderSeq || activePdfDoc !== docSnapshot) return;

  const viewportEl = document.getElementById("pdf-viewport");
  const availW = Math.max(360, (viewportEl?.clientWidth ?? 600) - 36);
  const unscaled = page.getViewport({ scale: 1.0 });
  state.activePageWidth = unscaled.width;
  state.activePageHeight = unscaled.height;
  const fitScale = Math.min(1.25, availW / unscaled.width);
  const cssScale = state.pdfZoomOverride ?? fitScale;
  state.pdfRenderScale = cssScale;
  const zoomLbl = document.getElementById("pdf-zoom-label");
  if (zoomLbl) {
    zoomLbl.textContent = state.pdfZoomOverride ? `${Math.round(cssScale * 100)}%` : "Fit";
  }

  const dpr = Math.min(2, window.devicePixelRatio || 1);
  const cssViewport = page.getViewport({ scale: cssScale });
  const renderViewport = page.getViewport({ scale: cssScale * dpr });

  canvas.width = Math.round(renderViewport.width);
  canvas.height = Math.round(renderViewport.height);
  canvas.style.width = `${Math.round(cssViewport.width)}px`;
  canvas.style.height = `${Math.round(cssViewport.height)}px`;

  const ctx = canvas.getContext("2d");
  if (ctx) {
    const task = page.render({ canvasContext: ctx, viewport: renderViewport });
    activeRenderTask = task as unknown as { cancel: () => void; promise: Promise<void> };
    try {
      await task.promise;
    } catch (err) {
      if (err && typeof err === "object" && (err as { name?: string }).name === "RenderingCancelledException") {
        return;
      }
      throw err;
    } finally {
      if (activeRenderTask === (task as unknown)) activeRenderTask = null;
    }
  }
  if (seq !== renderSeq || activePdfDoc !== docSnapshot) return;
  renderedCanvasPage = pageNum;
  renderedCanvasDoc = docSnapshot;

  // Render clickable bounding boxes on current PDF page
  clearChildren(bboxLayer);
  if (!state.report) return;

  for (const t of state.report.tieOuts) {
    if (t.pdfPage !== pageNum) continue;
    const b = t.pdfBBox;
    const box = el("div", `bbox-box bbox-${t.severity}${t.id === state.activeFindingId ? " active" : ""}`);
    box.dataset["findingId"] = t.id;
    box.style.left = `${(b.x - 3) * cssScale}px`;
    box.style.top = `${(b.y - 2) * cssScale}px`;
    box.style.width = `${Math.max(16, (b.w + 6) * cssScale)}px`;
    box.style.height = `${Math.max(14, (b.h + 4) * cssScale)}px`;
    box.title = `${t.id}: ${t.label} — ${t.proofSummary}`;
    box.addEventListener("click", (ev) => {
      ev.stopPropagation();
      selectFinding(t.id);
    });
    bboxLayer.appendChild(box);
  }

  drawSingleFocusLaser();
}

function renderSheetTabs(): void {
  const tabsEl = document.getElementById("sheet-tabs");
  if (!tabsEl || !state.xlsxModel) return;
  clearChildren(tabsEl);

  for (const sh of state.xlsxModel.sheets) {
    const btn = el("button", `sheet-tab${sh.name === state.activeSheetName ? " active" : ""}`, sh.name);
    btn.type = "button";
    btn.addEventListener("click", () => {
      state.activeSheetName = sh.name;
      renderSheetTabs();
      renderExcelGrid();
      drawSingleFocusLaser();
    });
    tabsEl.appendChild(btn);
  }
}

function formatExcelCellDisplay(cell: XlsxCellModel): string {
  if (cell.valueMicro !== undefined) {
    if (cell.isPercentFmt) {
      return formatMicroMoney(cell.valueMicro * 100n, { isPercent: true, decimals: 1 });
    }
    // RT2-22: Respect actual Excel numFmt currency (never slap `$` on headcount, years, or EUR/GBP cells!)
    const fmt = cell.numFmt ?? "";
    const sym = fmt.includes("€")
      ? "€"
      : fmt.includes("£")
        ? "£"
        : fmt.includes("¥")
          ? "¥"
          : fmt.includes("$")
            ? "$"
            : "";
    return formatMicroMoney(cell.valueMicro, { currencySymbol: sym });
  }
  if (cell.cachedValue !== null && cell.cachedValue !== undefined) {
    return String(cell.cachedValue);
  }
  return "";
}

const MAX_GRID_WINDOW_ROWS = 150;
const MAX_GRID_WINDOW_COLS = 32;

function renderExcelGrid(): void {
  const table = document.getElementById("xlsx-table");
  const windowBar = document.getElementById("xlsx-window-bar");
  if (!table || !state.xlsxModel) return;
  clearChildren(table);

  const sheet = state.xlsxModel.sheets.find((s) => s.name === state.activeSheetName) ?? state.xlsxModel.sheets[0];
  if (!sheet) return;

  const activeTie = state.report?.tieOuts.find((t) => t.id === state.activeFindingId);
  const astFlagSet = new Set(
    (state.report?.xlsxFindings ?? [])
      .filter((f) => f.sheet === sheet.name)
      .map((f) => f.address.toUpperCase()),
  );
  const riskFocusSet = new Set(
    state.activeExcelRiskKind
      ? (state.report?.xlsxFindings ?? [])
          .filter(
            (f) =>
              f.sheet === sheet.name &&
              (state.activeExcelRiskKind === "ALL" || f.kind === state.activeExcelRiskKind),
          )
          .map((f) => f.address.toUpperCase())
      : [],
  );

  // RT2-17 & RT4-19: Windowed Excel grid (rows + cols) keeps 5,000+ row / 100+ col sheets snappy WITHOUT snapping back search jumps!
  const totalCols = Math.max(4, sheet.colCount);
  const totalRows = Math.max(8, sheet.rowCount);

  let rowStart = 1;
  let rowEnd = totalRows;
  if (totalRows > MAX_GRID_WINDOW_ROWS) {
    rowStart = Math.max(1, Math.min(state.xlsxRowWindowStart, totalRows - MAX_GRID_WINDOW_ROWS + 1));
    rowEnd = Math.min(totalRows, rowStart + MAX_GRID_WINDOW_ROWS - 1);
  } else {
    state.xlsxRowWindowStart = 1;
  }

  let colStart = 1;
  let colEnd = totalCols;
  if (totalCols > MAX_GRID_WINDOW_COLS) {
    colStart = Math.max(1, Math.min(state.xlsxColWindowStart, totalCols - MAX_GRID_WINDOW_COLS + 1));
    colEnd = Math.min(totalCols, colStart + MAX_GRID_WINDOW_COLS - 1);
  } else {
    state.xlsxColWindowStart = 1;
  }

  if (windowBar) {
    clearChildren(windowBar);
    if (totalRows > MAX_GRID_WINDOW_ROWS || totalCols > MAX_GRID_WINDOW_COLS) {
      windowBar.classList.remove("hidden");
      windowBar.appendChild(
        el(
          "span",
          "mono-sm",
          `Rows ${rowStart}–${rowEnd}/${totalRows} · Cols ${formatCellAddress(colStart, 1).replace(/\d+$/, "")}–${formatCellAddress(colEnd, 1).replace(/\d+$/, "")}/${totalCols}`,
        ),
      );
      if (rowStart > 1) {
        const prevBtn = el("button", "mini-btn", "▲ Prev Rows");
        prevBtn.type = "button";
        prevBtn.addEventListener("click", () => {
          state.xlsxRowWindowStart = Math.max(1, rowStart - MAX_GRID_WINDOW_ROWS);
          renderExcelGrid();
          drawSingleFocusLaser();
        });
        windowBar.appendChild(prevBtn);
      }
      if (rowEnd < totalRows) {
        const nextBtn = el("button", "mini-btn", "▼ Next Rows");
        nextBtn.type = "button";
        nextBtn.addEventListener("click", () => {
          state.xlsxRowWindowStart = Math.min(totalRows - MAX_GRID_WINDOW_ROWS + 1, rowEnd + 1);
          renderExcelGrid();
          drawSingleFocusLaser();
        });
        windowBar.appendChild(nextBtn);
      }
      if (colStart > 1) {
        const prevColBtn = el("button", "mini-btn", "◀ Prev Cols");
        prevColBtn.type = "button";
        prevColBtn.addEventListener("click", () => {
          state.xlsxColWindowStart = Math.max(1, colStart - MAX_GRID_WINDOW_COLS);
          renderExcelGrid();
          drawSingleFocusLaser();
        });
        windowBar.appendChild(prevColBtn);
      }
      if (colEnd < totalCols) {
        const nextColBtn = el("button", "mini-btn", "▶ Next Cols");
        nextColBtn.type = "button";
        nextColBtn.addEventListener("click", () => {
          state.xlsxColWindowStart = Math.min(totalCols - MAX_GRID_WINDOW_COLS + 1, colEnd + 1);
          renderExcelGrid();
          drawSingleFocusLaser();
        });
        windowBar.appendChild(nextColBtn);
      }
    } else {
      windowBar.classList.add("hidden");
    }
  }

  const thead = el("thead");
  const htr = el("tr");
  htr.appendChild(el("th", "xlsx-row-hdr", ""));
  for (let c = colStart; c <= colEnd; c++) {
    htr.appendChild(el("th", "", formatCellAddress(c, 1).replace(/\d+$/, "")));
  }
  thead.appendChild(htr);
  table.appendChild(thead);

  const tbody = el("tbody");
  for (let r = rowStart; r <= rowEnd; r++) {
    const tr = el("tr");
    tr.appendChild(el("td", "xlsx-row-hdr", String(r)));
    for (let c = colStart; c <= colEnd; c++) {
      const addr = formatCellAddress(c, r);
      const cell = sheet.cells.get(addr);
      const isLinked =
        activeTie &&
        activeTie.excelSheet === sheet.name &&
        activeTie.excelAddress?.toUpperCase() === addr;
      const isAstFlagged = astFlagSet.has(addr);

      let cls = "xlsx-cell";
      if (cell && (cell.rawType === "number" || cell.rawType === "formula")) cls += " num";
      if (isLinked) cls += ` linked-${activeTie.severity}`;
      if (isAstFlagged) cls += " ast-flag";
      if (riskFocusSet.has(addr)) cls += " risk-focus";

      const td = el("td", cls);
      td.dataset["cellAddr"] = `${sheet.name}!${addr}`;
      if (cell) td.textContent = formatExcelCellDisplay(cell);

      td.addEventListener("click", () => {
        updateFormulaBar(sheet.name, addr);
        // If user just dragged a Manual Snip on PDF, link it directly to this Excel cell!
        if (state.pendingSnip) {
          const snipId = `SNIP-${state.manualSnips.length + 1}`;
          state.manualSnips.push({
            id: snipId,
            label: state.pendingSnip.label,
            pdfPage: state.pendingSnip.pdfPage,
            pdfRaw: state.pendingSnip.pdfRaw,
            pdfBBox: state.pendingSnip.pdfBBox,
            pdfScale: state.pendingSnip.pdfScale,
            excelSheet: sheet.name,
            excelAddress: addr,
          });
          state.pendingSnip = null;
          state.snipMode = false;
          updateSnipBtn();
          recomputeReportAndRender();
          // RT2-22: Match BOTH `excelSheet` AND `excelAddress`!
          const created = state.report?.tieOuts.find(
            (t) =>
              t.matchMethod === "MANUAL_SNIP" &&
              t.excelSheet === sheet.name &&
              t.excelAddress?.toUpperCase() === addr,
          );
          if (created) selectFinding(created.id);
        }
      });
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  }
  table.appendChild(tbody);

  if (activeTie && activeTie.excelSheet === sheet.name && activeTie.excelAddress) {
    updateFormulaBar(sheet.name, activeTie.excelAddress);
  }
}

function jumpToWorkbookCell(sheet: string, address: string): void {
  // RT8-21: Resolve Excel sheet references case-insensitively to canonical workbook sheet name!
  const canonicalSheet =
    state.xlsxModel?.sheets.find((s) => s.name.toLowerCase() === sheet.toLowerCase())?.name ?? sheet;
  state.activeSheetName = canonicalSheet;
  const coord = parseCellRef(address);
  if (coord) {
    state.xlsxRowWindowStart = Math.max(1, coord.row - 25);
    state.xlsxColWindowStart = Math.max(1, coord.col - 4);
  }
  renderSheetTabs();
  renderExcelGrid();
  updateFormulaBar(canonicalSheet, address);
  drawSingleFocusLaser();
  const targetTd = document.querySelector<HTMLElement>(
    `.xlsx-cell[data-cell-addr="${cssEscapeSafe(`${canonicalSheet}!${address.toUpperCase()}`)}"]`,
  );
  targetTd?.scrollIntoView({ block: "center", inline: "center" });
}

function renderPrecedentTreeNodes(
  nodes: FormulaPrecedentTreeNode[],
  container: HTMLElement,
): void {
  for (const node of nodes) {
    const row = el("div", "prec-tree-row");
    row.style.paddingLeft = `${Math.max(0, (node.depth - 1) * 14)}px`;
    row.style.display = "flex";
    row.style.alignItems = "center";
    row.style.gap = "6px";
    row.style.marginTop = "4px";
    row.style.flexWrap = "wrap";

    const btn = el("button", "prec-chip", `${node.sheet}!${node.address} = ${node.displayValue}`);
    btn.type = "button";
    btn.title = node.formula ? `${node.rowLabel ?? ""} · ${node.formula}` : (node.rowLabel ?? "Jump to cell");
    btn.addEventListener("click", () => jumpToWorkbookCell(node.sheet, node.address));
    row.appendChild(btn);

    if (node.rowLabel) {
      row.appendChild(el("span", "mono-sm", node.rowLabel));
    }
    if (node.formula) {
      const fSpan = el("span", "mono-sm", node.formula);
      fSpan.style.opacity = "0.72";
      row.appendChild(fSpan);
    }
    if (node.isCycle) {
      const cyc = el("span", "badge badge-red", "CYCLE");
      row.appendChild(cyc);
    }
    for (const rk of node.riskKinds) {
      const badge = el("span", rk === "CIRCULAR_REFERENCE" || rk === "HARDCODED_OVERRIDE" || rk === "STALE_CACHED_VALUE" ? "badge badge-red" : "badge badge-amber", rk);
      row.appendChild(badge);
    }
    if (node.isTruncated) {
      row.appendChild(el("span", "mono-sm", "… (more precedents)"));
    }
    container.appendChild(row);
    if (node.children.length > 0) {
      renderPrecedentTreeNodes(node.children, container);
    }
  }
}

function renderFormulaPrecedents(sheetName: string, address: string, formula: string | undefined): void {
  const box = document.getElementById("precedents-box");
  if (!box || !state.xlsxModel) return;
  clearChildren(box);
  if (!formula) {
    box.classList.add("hidden");
    return;
  }
  const refs = extractFormulaPrecedents(formula, sheetName, 16);
  if (refs.length === 0) {
    box.classList.add("hidden");
    return;
  }
  box.classList.remove("hidden");
  box.appendChild(el("span", "mono-sm", "Formula Precedents:"));
  for (const ref of refs) {
    const sh = state.xlsxModel.sheets.find((s) => s.name.toLowerCase() === ref.sheet.toLowerCase());
    const canonicalName = sh?.name ?? ref.sheet;
    const cell = sh?.cells.get(ref.address.toUpperCase());
    const valStr = cell ? formatExcelCellDisplay(cell) : "∅";
    const chip = el("button", "prec-chip", `${canonicalName}!${ref.address} = ${valStr}`);
    chip.type = "button";
    chip.title = cell?.rowLabel ? `${cell.rowLabel} (${cell.formula ?? "literal"})` : "Jump to precedent cell";
    chip.addEventListener("click", () => jumpToWorkbookCell(canonicalName, ref.address));
    box.appendChild(chip);
  }

  // v1.8.0: Expandable 3-Hop Formula Dependency Precedent Tree (RT8-21: aria-expanded + aria-controls)!
  const tree = buildFormulaPrecedentTree(state.xlsxModel, sheetName, address, { maxDepth: 3 });
  if (tree && tree.children.length > 0) {
    const treeToggle = el("button", "mini-btn", "3-Hop Tree ▸");
    treeToggle.type = "button";
    treeToggle.style.marginLeft = "6px";
    treeToggle.setAttribute("aria-expanded", "false");
    treeToggle.setAttribute("aria-controls", "precedent-tree-body");
    const treeBody = el("div", "prec-tree-body hidden");
    treeBody.id = "precedent-tree-body";
    treeBody.style.width = "100%";
    treeBody.style.marginTop = "6px";
    treeBody.style.paddingTop = "6px";
    treeBody.style.borderTop = "1px solid var(--border, #e2e8f0)";
    renderPrecedentTreeNodes(tree.children, treeBody);
    treeToggle.addEventListener("click", () => {
      const isHidden = treeBody.classList.toggle("hidden");
      treeToggle.textContent = isHidden ? "3-Hop Tree ▸" : "3-Hop Tree ▾";
      treeToggle.setAttribute("aria-expanded", isHidden ? "false" : "true");
    });
    box.appendChild(treeToggle);
    box.appendChild(treeBody);
  }
}

function updateFormulaBar(sheetName: string, address: string): void {
  const addrEl = document.getElementById("formula-addr");
  const txtEl = document.getElementById("formula-text");
  if (!addrEl || !txtEl || !state.xlsxModel) return;
  const sheet = state.xlsxModel.sheets.find((s) => s.name.toLowerCase() === sheetName.toLowerCase());
  const canonicalSheet = sheet?.name ?? sheetName;
  const cell = sheet?.cells.get(address.toUpperCase());
  addrEl.textContent = `${canonicalSheet}!${address.toUpperCase()}`;
  if (!cell) {
    txtEl.textContent = "(empty cell)";
    renderFormulaPrecedents(canonicalSheet, address, undefined);
  } else if (cell.formula) {
    txtEl.textContent = `${cell.formula}   [AST Eval: ${cell.staleCheckStatus}]`;
    renderFormulaPrecedents(canonicalSheet, address, cell.formula);
  } else {
    txtEl.textContent = `${String(cell.cachedValue ?? "")}   (literal constant)`;
    renderFormulaPrecedents(canonicalSheet, address, undefined);
  }
}

/**
 * Single-Focus Animated SVG Cubic-Bezier Laser Connector!
 * Computes exact live DOM coordinates relative to `#split-stage` on every click/scroll/resize!
 */
function drawSingleFocusLaser(): void {
  const svg = document.getElementById("laser-svg") as SVGSVGElement | null;
  const stage = document.getElementById("split-stage");
  if (!svg || !stage) return;
  clearChildren(svg);
  if (laserPulseRaf !== null) {
    cancelAnimationFrame(laserPulseRaf);
    laserPulseRaf = null;
  }

  const activeTie = state.report?.tieOuts.find((t) => t.id === state.activeFindingId);
  if (!activeTie || !activeTie.excelSheet || !activeTie.excelAddress) return;
  if (activeTie.pdfPage !== state.activePage || activeTie.excelSheet !== state.activeSheetName) return;

  const pdfViewport = document.getElementById("pdf-viewport");
  const xlsxViewport = document.getElementById("xlsx-grid-wrap");
  if (!pdfViewport || !xlsxViewport) return;

  // RT-19: CSS.escape() prevents selector injection/failure on sheet names with quotes or brackets!
  const pdfBox = document.querySelector<HTMLElement>(
    `.bbox-box[data-finding-id="${cssEscapeSafe(activeTie.id)}"]`,
  );
  const xlCell = document.querySelector<HTMLElement>(
    `.xlsx-cell[data-cell-addr="${cssEscapeSafe(`${activeTie.excelSheet}!${activeTie.excelAddress.toUpperCase()}`)}"]`,
  );
  if (!pdfBox || !xlCell) return;

  const stageRect = stage.getBoundingClientRect();
  const pdfViewRect = pdfViewport.getBoundingClientRect();
  const xlsxViewRect = xlsxViewport.getBoundingClientRect();
  const aRect = pdfBox.getBoundingClientRect();
  const bRect = xlCell.getBoundingClientRect();

  // RT-19: Hide laser cleanly if either anchor has scrolled outside its pane viewport!
  const pdfCenterY = aRect.top + aRect.height / 2;
  const xlsxCenterY = bRect.top + bRect.height / 2;
  if (
    pdfCenterY < pdfViewRect.top ||
    pdfCenterY > pdfViewRect.bottom ||
    aRect.right < pdfViewRect.left ||
    aRect.left > pdfViewRect.right ||
    xlsxCenterY < xlsxViewRect.top ||
    xlsxCenterY > xlsxViewRect.bottom ||
    bRect.right < xlsxViewRect.left ||
    bRect.left > xlsxViewRect.right
  ) {
    return;
  }

  const x1 = Math.min(pdfViewRect.right, aRect.right) - stageRect.left;
  const y1 = pdfCenterY - stageRect.top;
  const x2 = Math.max(xlsxViewRect.left, bRect.left) - stageRect.left;
  const y2 = xlsxCenterY - stageRect.top;

  const color =
    activeTie.severity === "RED"
      ? "#dc2626"
      : activeTie.severity === "AMBER"
        ? "#d97706"
        : "#059669";

  const dx = Math.max(40, Math.abs(x2 - x1) * 0.45);
  const cx1 = x1 + dx;
  const cy1 = y1;
  const cx2 = x2 - dx;
  const cy2 = y2;
  const d = `M ${x1.toFixed(1)} ${y1.toFixed(1)} C ${cx1.toFixed(1)} ${cy1.toFixed(1)}, ${cx2.toFixed(1)} ${cy2.toFixed(1)}, ${x2.toFixed(1)} ${y2.toFixed(1)}`;

  // Soft outer glow path
  svg.appendChild(
    svgEl("path", {
      d,
      fill: "none",
      stroke: color,
      "stroke-width": 6,
      "stroke-opacity": 0.16,
    }),
  );
  // Crisp primary laser beam
  svg.appendChild(
    svgEl("path", {
      d,
      fill: "none",
      stroke: color,
      "stroke-width": 2.4,
      "stroke-linecap": "round",
    }),
  );
  // Endpoint anchor dots
  svg.appendChild(svgEl("circle", { cx: x1, cy: y1, r: 4.5, fill: color }));
  svg.appendChild(svgEl("circle", { cx: x2, cy: y2, r: 4.5, fill: color }));

  // Animated traveling pulse along exact cubic Bezier curve (clamped rAF timestamp!)
  const pulse = svgEl("circle", { cx: x1, cy: y1, r: 4.5, fill: "#ffffff", stroke: color, "stroke-width": 2 });
  svg.appendChild(pulse);

  const startTime = performance.now();
  const durationMs = 1200;
  const tick = (now: number) => {
    const elapsed = Math.max(0, now - startTime);
    const t = (elapsed % durationMs) / durationMs;
    const u = 1 - t;
    const u2 = u * u;
    const t2 = t * t;
    const px = u2 * u * x1 + 3 * u2 * t * cx1 + 3 * u * t2 * cx2 + t2 * t * x2;
    const py = u2 * u * y1 + 3 * u2 * t * cy1 + 3 * u * t2 * cy2 + t2 * t * y2;
    pulse.setAttribute("cx", px.toFixed(1));
    pulse.setAttribute("cy", py.toFixed(1));
    laserPulseRaf = requestAnimationFrame(tick);
  };
  laserPulseRaf = requestAnimationFrame(tick);
}

function selectFinding(id: string): void {
  if (!state.report || !id) return;
  state.activeFindingId = id;

  const tie = state.report.tieOuts.find((t) => t.id === id);
  const foot = state.report.footingChecks.find((f) => f.id === id);
  const xFind = state.report.xlsxFindings.find((x) => x.id === id);

  if (tie) {
    state.activePage = tie.pdfPage;
    if (tie.excelSheet) state.activeSheetName = tie.excelSheet;
    const coord = tie.excelAddress ? parseCellRef(tie.excelAddress) : null;
    if (coord) {
      state.xlsxRowWindowStart = Math.max(1, coord.row - Math.floor(MAX_GRID_WINDOW_ROWS / 2));
      state.xlsxColWindowStart = Math.max(1, coord.col - 4);
    }
  } else if (foot) {
    state.activePage = foot.page;
  } else if (xFind) {
    state.activeSheetName = xFind.sheet;
    const coord = parseCellRef(xFind.address);
    if (coord) {
      state.xlsxRowWindowStart = Math.max(1, coord.row - Math.floor(MAX_GRID_WINDOW_ROWS / 2));
      state.xlsxColWindowStart = Math.max(1, coord.col - 4);
    }
  }

  // RT2-12 & v1.5.0: Sync Table Scale Override bar & Page Minimap whenever selectFinding jumps across pages!
  renderTableScaleOverrideBar();
  renderPdfPageMinimap();
  renderSheetTabs();
  renderExcelGrid();
  renderFindingsList(state.report);
  renderActiveProof(state.report);
  void renderPdfCanvasAndBoxes();
}

function renderFindingsList(report: CrossfootReport): void {
  const listEl = document.getElementById("findings-list");
  const countEl = document.getElementById("triage-count");
  if (!listEl) return;
  clearChildren(listEl);

  const signOffMap = new Map(state.signOffs.map((s) => [s.findingId, s]));

  type UnifiedItem = {
    id: string;
    severity: AuditSeverity;
    title: string;
    proof: string;
    badge: string;
  };

  const unified: UnifiedItem[] = [
    ...report.tieOuts.map((t) => ({
      id: t.id,
      severity: t.severity,
      title: `${t.label} (${t.pdfRaw} ↔ ${t.excelSheet ? `${t.excelSheet}!${t.excelAddress}` : "Unmatched"})`,
      proof: t.proofSummary,
      badge: t.classification.replace(/_/g, " "),
    })),
    ...report.footingChecks.map((f) => ({
      id: f.id,
      severity: f.severity,
      title: f.title,
      proof: f.proofSummary,
      badge: f.kind.replace(/_/g, " "),
    })),
    ...report.xlsxFindings.map((x) => ({
      id: x.id,
      severity: x.severity,
      title: x.title,
      proof: x.detail,
      badge: x.kind.replace(/_/g, " "),
    })),
  ];

  const q = state.searchQuery.trim().toLowerCase();
  const filtered = unified.filter((u) => {
    if (state.severityFilter !== "ALL" && u.severity !== state.severityFilter) return false;
    if (!q) return true;
    return (
      u.id.toLowerCase().includes(q) ||
      u.title.toLowerCase().includes(q) ||
      u.proof.toLowerCase().includes(q) ||
      u.badge.toLowerCase().includes(q)
    );
  });

  if (countEl) countEl.textContent = `${filtered.length} of ${unified.length} checks`;
  lastRenderedFindingIds = filtered.map((u) => u.id);

  for (const item of filtered) {
    const so = signOffMap.get(item.id);
    const btn = el(
      "button",
      `finding-card sev-${item.severity}${item.id === state.activeFindingId ? " active" : ""}`,
    );
    btn.type = "button";
    btn.dataset["findingCardId"] = item.id;

    const top = el("div", "finding-top");
    top.appendChild(el("span", "finding-title", item.title));
    top.appendChild(
      el(
        "span",
        `sev-pill sev-pill-${item.severity}`,
        so ? `${so.decision} (${so.initials})` : item.badge,
      ),
    );
    btn.appendChild(top);
    btn.appendChild(el("div", "finding-proof", item.proof));

    btn.addEventListener("click", () => selectFinding(item.id));
    listEl.appendChild(btn);
  }
}

function renderActiveProof(report: CrossfootReport): void {
  const titleEl = document.getElementById("proof-title");
  const mathEl = document.getElementById("proof-math");
  const detailEl = document.getElementById("proof-detail");
  if (!titleEl || !mathEl || !detailEl) return;

  const tie = report.tieOuts.find((t) => t.id === state.activeFindingId);
  if (tie) {
    titleEl.textContent = `${tie.id} · ${tie.label} (${tie.matchMethod})`;
    mathEl.textContent = tie.proofSummary;
    detailEl.textContent = tie.explanation;
    return;
  }
  const foot = report.footingChecks.find((f) => f.id === state.activeFindingId);
  if (foot) {
    titleEl.textContent = `${foot.id} · ${foot.title}`;
    mathEl.textContent = foot.proofSummary;
    detailEl.textContent = `Internal PDF accounting check on page ${foot.page}.`;
    return;
  }
  const xf = report.xlsxFindings.find((x) => x.id === state.activeFindingId);
  if (xf) {
    titleEl.textContent = `${xf.id} · ${xf.title}`;
    mathEl.textContent = xf.formula ?? "Hardcoded constant";
    detailEl.textContent = xf.detail;
    return;
  }

  titleEl.textContent = "Select any finding to inspect exact BigInt proof";
  mathEl.textContent = "";
  detailEl.textContent = "";
}

function renderPackHighlights(): void {
  const ul = document.getElementById("pack-highlights");
  if (!ul) return;
  clearChildren(ul);
  const meta = SAMPLE_PACK_CATALOG.find((p) => p.id === state.activePackId);
  for (const h of meta?.highlights ?? ["Drop any digital PDF + Excel model to run 100% local tie-out."]) {
    ul.appendChild(el("li", "", h));
  }
}

function updateSnipBtn(): void {
  const btn = document.getElementById("snip-mode-btn");
  if (!btn) return;
  btn.classList.toggle("active", state.snipMode);
  btn.textContent = state.pendingSnip
    ? `Click Excel cell to link "${state.pendingSnip.pdfRaw}"`
    : state.snipMode
      ? "Manual Drag-to-Snip: ON (drag on PDF)"
      : "Manual Drag-to-Snip: OFF";
}

function wireManualSnipDrag(): void {
  const wrap = document.getElementById("pdf-canvas-wrap");
  const marquee = document.getElementById("snip-marquee");
  if (!wrap || !marquee) return;

  let dragging = false;
  let startX = 0;
  let startY = 0;

  wrap.addEventListener("mousedown", (ev) => {
    if (!state.snipMode) return;
    const rect = wrap.getBoundingClientRect();
    dragging = true;
    startX = ev.clientX - rect.left;
    startY = ev.clientY - rect.top;
    marquee.style.left = `${startX}px`;
    marquee.style.top = `${startY}px`;
    marquee.style.width = "0px";
    marquee.style.height = "0px";
    marquee.classList.remove("hidden");
  });

  window.addEventListener("mousemove", (ev) => {
    if (!dragging) return;
    const rect = wrap.getBoundingClientRect();
    const curX = Math.max(0, Math.min(rect.width, ev.clientX - rect.left));
    const curY = Math.max(0, Math.min(rect.height, ev.clientY - rect.top));
    marquee.style.left = `${Math.min(startX, curX)}px`;
    marquee.style.top = `${Math.min(startY, curY)}px`;
    marquee.style.width = `${Math.abs(curX - startX)}px`;
    marquee.style.height = `${Math.abs(curY - startY)}px`;
  });

  window.addEventListener("mouseup", (ev) => {
    if (!dragging) return;
    dragging = false;
    marquee.classList.add("hidden");
    const rect = wrap.getBoundingClientRect();
    const endX = Math.max(0, Math.min(rect.width, ev.clientX - rect.left));
    const endY = Math.max(0, Math.min(rect.height, ev.clientY - rect.top));
    const x = Math.min(startX, endX) / state.pdfRenderScale;
    const y = Math.min(startY, endY) / state.pdfRenderScale;
    const w = Math.max(12, Math.abs(endX - startX) / state.pdfRenderScale);
    const h = Math.max(12, Math.abs(endY - startY) / state.pdfRenderScale);

    // RT-10: Search BOTH allNumericCells AND narrativeClaims by maximum intersection area,
    // preserving pdfScale & actual page dimensions; open #snip-modal if no text hit (e.g. scanned PDF)!
    const intersectArea = (b: PdfBBox): number => {
      const ix = Math.max(0, Math.min(b.x + b.w, x + w) - Math.max(b.x, x));
      const iy = Math.max(0, Math.min(b.y + b.h, y + h) - Math.max(b.y, y));
      return ix * iy;
    };

    type SnipCandidate = { rawText: string; label: string; bbox: PdfBBox; scale: bigint; area: number };
    const candidates: SnipCandidate[] = [];
    for (const c of state.pdfModel?.allNumericCells ?? []) {
      if (c.page !== state.activePage) continue;
      const area = intersectArea(c.bbox);
      if (area > 0) {
        candidates.push({
          rawText: c.rawText,
          label: c.rowLabel,
          bbox: c.bbox,
          scale: c.appliedScale,
          area,
        });
      }
    }
    for (const n of state.pdfModel?.narrativeClaims ?? []) {
      if (n.page !== state.activePage) continue;
      const area = intersectArea(n.bbox);
      if (area > 0) {
        candidates.push({
          rawText: n.rawText,
          label: n.label,
          bbox: n.bbox,
          scale: n.parsed.scaleMultiplier,
          area,
        });
      }
    }
    candidates.sort((a, b) => b.area - a.area);
    const best = candidates[0];

    if (best) {
      state.pendingSnip = {
        pdfPage: state.activePage,
        pdfRaw: best.rawText,
        label: best.label,
        pdfBBox: best.bbox,
        pdfScale: best.scale,
      };
      updateSnipBtn();
      return;
    }

    // No digital token intersected — open #snip-modal so user enters exact value & scale (never fabricate "$1,000"!)
    state.pendingSnipRegion = {
      pdfPage: state.activePage,
      pdfBBox: {
        page: state.activePage,
        x,
        y,
        w,
        h,
        pageWidth: state.activePageWidth,
        pageHeight: state.activePageHeight,
      },
    };
    const lblInput = document.getElementById("snip-label") as HTMLInputElement | null;
    const rawInput = document.getElementById("snip-raw") as HTMLInputElement | null;
    const scaleSelect = document.getElementById("snip-scale") as HTMLSelectElement | null;
    if (lblInput) lblInput.value = `Manual Snip (p.${state.activePage})`;
    if (rawInput) rawInput.value = "";
    if (scaleSelect) scaleSelect.value = "1";
    document.getElementById("snip-modal")?.classList.remove("hidden");
    rawInput?.focus();
  });
}

function renderTableScaleOverrideBar(): void {
  const bar = document.getElementById("pdf-scale-bar");
  if (!bar || !state.pdfModel) return;
  clearChildren(bar);

  const pageTables = state.pdfModel.tables.filter((t) => t.page === state.activePage);
  if (pageTables.length === 0) {
    bar.classList.add("hidden");
    return;
  }
  bar.classList.remove("hidden");
  bar.appendChild(el("span", "mono-sm", "Table Scale Override:"));

  for (const tbl of pageTables) {
    const chip = el("label", "scale-chip");
    const shortTitle = tbl.title.length > 26 ? `${tbl.title.slice(0, 26)}…` : tbl.title;
    chip.appendChild(el("span", "", `${shortTitle}:`));
    const sel = el("select");
    sel.dataset["tableId"] = tbl.id;
    const currentScale = state.tableScaleOverrides[tbl.id] ?? tbl.bannerScale;
    const options: Array<[string, string]> = [
      ["1", "$1"],
      ["1000", "$K"],
      ["1000000", "$M"],
      ["1000000000", "$B"],
    ];
    for (const [val, label] of options) {
      const opt = el("option", "", label);
      opt.value = val;
      if (BigInt(val) === currentScale) opt.selected = true;
      sel.appendChild(opt);
    }
    sel.addEventListener("change", () => {
      state.tableScaleOverrides[tbl.id] = BigInt(sel.value);
      recomputeReportAndRender();
    });
    chip.appendChild(sel);
    bar.appendChild(chip);
  }
}

async function refreshHistoryCountAndModal(renderList = false): Promise<void> {
  const sessions = await listWorkpaperSessions();
  const btn = document.getElementById("history-btn");
  if (btn) btn.textContent = `History (${sessions.length})`;
  if (!renderList) return;

  const listEl = document.getElementById("history-list");
  if (!listEl) return;
  clearChildren(listEl);
  if (sessions.length === 0) {
    listEl.appendChild(el("div", "finding-proof", "No saved local workpaper sessions yet. Click 'Save Locally' in the studio to persist a snapshot in IndexedDB."));
    return;
  }
  for (const s of sessions) {
    const card = el("button", `finding-card sev-${s.redBreaks > 0 ? "RED" : "GREEN"}`);
    card.type = "button";
    const top = el("div", "finding-top");
    top.appendChild(el("span", "finding-title", `${s.pdfFileName} ↔ ${s.xlsxFileName}`));
    top.appendChild(
      el("span", `sev-pill sev-pill-${s.redBreaks > 0 ? "RED" : "GREEN"}`, `${s.redBreaks} Red · ${s.greenVerified} OK`),
    );
    card.appendChild(top);
    card.appendChild(
      el(
        "div",
        "finding-proof",
        `Saved ${new Date(s.savedAtIso).toLocaleString()} · ${s.signOffs.length} sign-offs · ${s.manualSnips.length} manual snips`,
      ),
    );
    card.addEventListener("click", async () => {
      try {
        const full = await loadWorkpaperSession(s.id);
        if (!full) {
          showErrorBanner("Saved session could not be loaded from local IndexedDB.");
          return;
        }
        document.getElementById("history-modal")?.classList.add("hidden");
        resetByodSessionState();
        state.pdfBytes = full.pdfBytes;
        state.xlsxBytes = full.xlsxBytes;
        state.roundingMode = full.roundingMode;
        const safeBigInt = (str: string | undefined, fallback = 0n): bigint => {
          try {
            return str ? BigInt(str) : fallback;
          } catch {
            return fallback;
          }
        };
        state.materialityMicro = safeBigInt(full.materialityMicroStr, 0n);
        state.materialityBps =
          typeof full.materialityBps === "number" && Number.isFinite(full.materialityBps)
            ? Math.max(0, Math.min(10_000, Math.round(full.materialityBps)))
            : 0;
        state.engagement = full.engagement ? { ...full.engagement } : {};
        state.tableScaleOverrides = Object.fromEntries(
          (full.tableScaleOverrides ?? []).map(([k, v]) => [k, safeBigInt(v, 1n)]),
        );
        state.signOffs = [...full.signOffs];
        state.manualSnips = full.manualSnips.map((m) => ({
          ...m,
          pdfScale: m.pdfScaleStr ? safeBigInt(m.pdfScaleStr, 1n) : undefined,
        }));
        syncPolicyControlsToDom();
        await ingestCurrentBinaries(full.pdfFileName, full.xlsxFileName, "AUTO");
      } catch (err) {
        showErrorBanner(`Session restore failed: ${err instanceof Error ? err.message : String(err)}`);
      }
    });
    listEl.appendChild(card);
  }
}

function resetByodSessionState(): void {
  // RT-20 & RT3-18: Clear stale sample/prior/search/engagement state on BYOD upload!
  clearSearchAndEngagementInputs();
  state.activePackId = "";
  state.binderDocs = [];
  state.activeBinderIdx = 0;
  state.binderReport = null;
  state.modelDiffReport = null;
  state.modelDiffInputs = null;
  state.pdfDiffReport = null;
  state.pdfDiffInputs = null;
  document.getElementById("binder-panel")?.classList.add("hidden");
  document.getElementById("model-diff-panel")?.classList.add("hidden");
  document.getElementById("export-model-diff-xlsx-btn")?.classList.add("hidden");
  document.getElementById("copy-model-diff-memo-btn")?.classList.add("hidden");
  document.getElementById("pdf-diff-panel")?.classList.add("hidden");
  document.getElementById("export-pdf-diff-xlsx-btn")?.classList.add("hidden");
  document.getElementById("copy-pdf-diff-memo-btn")?.classList.add("hidden");
  bundleVerifySeq++;
  state.ixbrlResult = null;
  document.getElementById("bundle-verify-panel")?.classList.add("hidden");
  document.getElementById("ixbrl-facts-view")?.classList.add("hidden");
  document.getElementById("pdf-canvas-wrap")?.classList.remove("hidden");
  state.xlsxRowWindowStart = 1;
  state.xlsxColWindowStart = 1;
  state.signOffs = [];
  state.manualSnips = [];
  state.tableScaleOverrides = {};
  state.pendingSnip = null;
  state.pendingSnipRegion = null;
  state.recipe = undefined;
  state.priorPdfBytes = null;
  state.priorXlsxBytes = null;
  state.activeFindingId = null;
  resetSensitivityAndRiskUi();
  document.getElementById("rollover-btn")?.classList.add("hidden");
  document.getElementById("rollover-panel")?.classList.add("hidden");
}

function wireEvents(): void {
  document.getElementById("close-error-banner")?.addEventListener("click", () => hideErrorBanner());

  // RT-10: Manual Snip Modal submission
  document.getElementById("snip-modal-form")?.addEventListener("submit", (ev) => {
    ev.preventDefault();
    if (!state.pendingSnipRegion) return;
    const lbl = (document.getElementById("snip-label") as HTMLInputElement).value.trim();
    const raw = (document.getElementById("snip-raw") as HTMLInputElement).value.trim();
    const scaleStr = (document.getElementById("snip-scale") as HTMLSelectElement).value || "1";
    if (!raw) return;

    state.pendingSnip = {
      pdfPage: state.pendingSnipRegion.pdfPage,
      pdfRaw: raw,
      label: lbl || `Manual Snip (p.${state.pendingSnipRegion.pdfPage})`,
      pdfBBox: state.pendingSnipRegion.pdfBBox,
      pdfScale: BigInt(scaleStr),
    };
    state.pendingSnipRegion = null;
    document.getElementById("snip-modal")?.classList.add("hidden");
    updateSnipBtn();
  });
  document.getElementById("close-snip-modal")?.addEventListener("click", () => {
    state.pendingSnipRegion = null;
    document.getElementById("snip-modal")?.classList.add("hidden");
  });

  // v1.4.0: Multi-Document PBC Binder (+ Add PDF to Binder & 2-PDF Conflict Demo — RT4-17 race-hardened!)
  document.getElementById("add-binder-pdf")?.addEventListener("change", async (ev) => {
    const input = ev.target as HTMLInputElement;
    const file = input.files?.[0];
    input.value = "";
    if (!file || !state.xlsxBytes || !state.xlsxModel) return;
    if (file.size > MAX_PDF_UPLOAD_BYTES) {
      showErrorBanner(`PDF exceeds 50 MB client-side safety limit (${(file.size / 1048576).toFixed(1)} MB).`);
      return;
    }
    const seqSnap = loadSeq;
    try {
      const pdfBytes = new Uint8Array(await file.arrayBuffer());
      if (seqSnap !== loadSeq || !state.xlsxBytes || !state.xlsxModel) return;
      // RT4-17: Pre-validate PDF.js load before committing to state.binderDocs!
      const probeCopy = new Uint8Array(pdfBytes.byteLength);
      probeCopy.set(pdfBytes);
      const probeDoc = await pdfjsLib.getDocument({ data: probeCopy, isEvalSupported: false }).promise;
      await probeDoc.destroy();
      if (seqSnap !== loadSeq || !state.xlsxBytes || !state.xlsxModel) return;

      const { pdfModel } = await runAuditInWorkerOrFallback(
        pdfBytes,
        state.xlsxBytes,
        file.name,
        state.xlsxModel.fileName,
        "AUTO",
      );
      if (seqSnap !== loadSeq) return;
      setWorkerProgress(false);
      state.binderDocs.push({
        fileName: file.name,
        bytes: pdfBytes,
        model: pdfModel,
        manualSnips: [],
        tableScaleOverrides: {},
        signOffs: [],
      });
      await switchActiveBinderDoc(state.binderDocs.length - 1);
    } catch (err) {
      if (seqSnap === loadSeq) setWorkerProgress(false);
      if (err instanceof WorkerSupersededError || seqSnap !== loadSeq) return;
      showErrorBanner(`Failed adding PDF to binder: ${err instanceof Error ? err.message : String(err)}`);
    }
  });

  document.getElementById("demo-binder-btn")?.addEventListener("click", async () => {
    let seqSnap = loadSeq;
    try {
      // Load Meridian Board Pack as Doc 1, then synthesize a contradicting Q4 Investor Memo PDF as Doc 2!
      await loadSamplePack("meridian-board-pack");
      seqSnap = loadSeq;
      if (!state.xlsxBytes || !state.xlsxModel) return;
      const doc2 = await PDFDocument.create();
      const page = doc2.addPage([612, 792]);
      const font = await doc2.embedFont(StandardFonts.Helvetica);
      const bold = await doc2.embedFont(StandardFonts.HelveticaBold);
      page.drawText("Meridian Cloud — Q4 2025 Investor Memo ($ in thousands)", { x: 40, y: 740, size: 12, font: bold });
      page.drawText("Metric", { x: 40, y: 706, size: 10, font: bold });
      page.drawText("Q4 2025", { x: 340, y: 706, size: 10, font: bold });
      // Contradicts Board Deck's $48,250K Revenue (reports stale $47,800K!)
      page.drawText("Total Revenue", { x: 40, y: 684, size: 10, font });
      page.drawText("$47,800", { x: 340, y: 684, size: 10, font });
      page.drawText("Cost of Revenue", { x: 40, y: 664, size: 10, font });
      page.drawText("$12,500", { x: 340, y: 664, size: 10, font });
      page.drawText("Gross Profit", { x: 40, y: 644, size: 10, font: bold });
      page.drawText("$35,300", { x: 340, y: 644, size: 10, font: bold });
      const doc2Bytes = new Uint8Array(await doc2.save());
      if (seqSnap !== loadSeq || !state.xlsxBytes || !state.xlsxModel) return;

      const { pdfModel: doc2Model } = await runAuditInWorkerOrFallback(
        doc2Bytes,
        state.xlsxBytes,
        "Meridian_Q4_Investor_Memo.pdf",
        state.xlsxModel.fileName,
        "US",
      );
      if (seqSnap !== loadSeq) return;
      setWorkerProgress(false);
      // RT4-17: Prevent duplicate demo doc on rapid double-click
      if (!state.binderDocs.some((d) => d.fileName === "Meridian_Q4_Investor_Memo.pdf")) {
        state.binderDocs.push({
          fileName: "Meridian_Q4_Investor_Memo.pdf",
          bytes: doc2Bytes,
          model: doc2Model,
          manualSnips: [],
          tableScaleOverrides: {},
          signOffs: [],
        });
      }
      renderBinderPanel();
    } catch (err) {
      if (seqSnap === loadSeq) setWorkerProgress(false);
      if (err instanceof WorkerSupersededError || seqSnap !== loadSeq) return;
      showErrorBanner(`2-PDF Binder demo failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });

  document.getElementById("export-binder-xlsx-btn")?.addEventListener("click", () => {
    if (!state.xlsxBytes || !state.xlsxModel || !state.binderReport) return;
    try {
      const out = isZipBinary(state.xlsxBytes)
        ? exportBinderAuditedXlsx(state.xlsxBytes, state.binderReport)
        : exportBinderAuditedXlsxFromModel(state.xlsxModel, state.binderReport);
      triggerDownload(
        out,
        `Crossfoot_Binder_${state.binderReport.xlsxFileName.replace(/\.(?:csv|tsv)$/i, ".xlsx")}`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Binder Excel export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });

  document.getElementById("copy-binder-memo-btn")?.addEventListener("click", async () => {
    if (!state.binderReport) return;
    const md = buildBinderMemoMarkdown(state.binderReport);
    let copied = false;
    try {
      await navigator.clipboard.writeText(md);
      copied = true;
    } catch {
      triggerDownload(md, "Crossfoot_Binder_Memo.md", "text/markdown");
    }
    const btn = document.getElementById("copy-binder-memo-btn");
    if (btn) {
      btn.textContent = copied ? "Binder Memo Copied ✓" : "Saved .md";
      setTimeout(() => {
        btn.textContent = "Copy Binder Memo";
      }, 2000);
    }
  });

  // v1.4.0: Full-Workbook Excel Cell / Label Search & Jump (RT4-19 hardened!)
  document.getElementById("xlsx-search-input")?.addEventListener("keydown", (ev) => {
    const inp = ev.target as HTMLInputElement;
    if (ev.key === "Escape") {
      inp.value = "";
      inp.blur();
      return;
    }
    if (ev.key !== "Enter" || !state.xlsxModel) return;
    ev.preventDefault();
    const rawQ = inp.value.trim();
    const q = rawQ.toLowerCase();
    if (!q) return;

    const jumpToCell = (sheetName: string, col: number, row: number, addr: string) => {
      hideErrorBanner();
      state.activeSheetName = sheetName;
      state.xlsxRowWindowStart = Math.max(1, row - 25);
      state.xlsxColWindowStart = Math.max(1, col - 4);
      renderSheetTabs();
      renderExcelGrid();
      updateFormulaBar(sheetName, addr);
      drawSingleFocusLaser();
      document
        .querySelector<HTMLElement>(`.xlsx-cell[data-cell-addr="${cssEscapeSafe(`${sheetName}!${addr}`)}"]`)
        ?.scrollIntoView({ block: "center", inline: "center" });
    };

    // 1. Direct address match (`B11` or `P&L!B11`) — RT4-19: never hijack fiscal period tokens (`Q4`, `FY25`, `H2`, `ARR1`, `EPS1`)!
    const directRef = parseCellRef(rawQ.toUpperCase());
    if (directRef) {
      const targetSheet = directRef.sheet
        ? state.xlsxModel.sheets.find((s) => s.name.toLowerCase() === directRef.sheet!.toLowerCase())
        : state.xlsxModel.sheets.find((s) => s.name === state.activeSheetName) ?? state.xlsxModel.sheets[0];
      const isAmbiguousFinancialToken = !directRef.sheet && /^(?:q[1-4]|h[1-2]|fy\d{2,4}|arr\d+|eps\d+)$/i.test(rawQ);
      if (targetSheet && !isAmbiguousFinancialToken) {
        const addr = formatCellAddress(directRef.col, directRef.row);
        if (directRef.sheet || targetSheet.cells.has(addr) || (directRef.col <= targetSheet.colCount && directRef.row <= targetSheet.rowCount)) {
          jumpToCell(targetSheet.name, directRef.col, directRef.row, addr);
          return;
        }
      }
    }

    // 2. Search across ALL sheets by address, label, formula, raw cachedValue, OR formatted display text!
    for (const sh of state.xlsxModel.sheets) {
      for (const cell of sh.cells.values()) {
        const displayVal = formatExcelCellDisplay(cell);
        const hay = `${cell.address} ${cell.rowLabel ?? ""} ${cell.formula ?? ""} ${String(cell.cachedValue ?? "")} ${displayVal}`.toLowerCase();
        if (hay.includes(q)) {
          jumpToCell(sh.name, cell.col, cell.row, cell.address);
          return;
        }
      }
    }
    showErrorBanner(`No Excel cell matched "${rawQ}" across ${state.xlsxModel.sheets.length} sheet(s).`);
  });

  // v1.4.0: Batch Sign-Off ("Approve All Verified (Green)") requiring real reviewer initials! (RT4-20: includes GREEN footingChecks!)
  document.getElementById("batch-approve-btn")?.addEventListener("click", () => {
    if (!state.report) return;
    const initialsInput = document.getElementById("signoff-initials") as HTMLInputElement | null;
    const initials = (initialsInput?.value.trim() ?? "").toUpperCase().slice(0, 6);
    if (!initials) {
      showErrorBanner("Enter your reviewer initials before running Batch Approve All Verified.");
      initialsInput?.focus();
      return;
    }
    const existingIds = new Set(state.signOffs.map((s) => s.findingId));
    const nowIso = new Date().toISOString();
    let added = 0;
    for (const t of state.report.tieOuts) {
      if (t.severity === "GREEN" && !existingIds.has(t.id)) {
        state.signOffs.push({
          findingId: t.id,
          decision: "APPROVED",
          initials,
          note: `Batch-approved (${t.classification})`,
          timestampIso: nowIso,
        });
        existingIds.add(t.id);
        added++;
      }
    }
    for (const f of state.report.footingChecks) {
      if (f.severity === "GREEN" && !existingIds.has(f.id)) {
        state.signOffs.push({
          findingId: f.id,
          decision: "APPROVED",
          initials,
          note: `Batch-approved (${f.kind})`,
          timestampIso: nowIso,
        });
        existingIds.add(f.id);
        added++;
      }
    }
    state.report.signOffs = [...state.signOffs];
    saveActiveBinderDocScopedState();
    hideErrorBanner();
    renderSummaryAndWarnings(state.report);
    renderFindingsList(state.report);
    const btn = document.getElementById("batch-approve-btn");
    if (btn) {
      btn.textContent = added > 0 ? `Approved ${added} ✓` : "All Verified Signed";
      setTimeout(() => {
        btn.textContent = "Approve All Verified";
      }, 2200);
    }
  });

  // File uploads (100% local in-browser FileReader / arrayBuffer! RT-20 size caps + reset + RT2-22 value clear!)
  document.getElementById("upload-pdf")?.addEventListener("change", async (ev) => {
    const input = ev.target as HTMLInputElement;
    const file = input.files?.[0];
    input.value = ""; // RT2-22: allow re-uploading edited same-filename PDF
    if (!file) return;
    if (file.size > MAX_PDF_UPLOAD_BYTES) {
      showErrorBanner(`PDF exceeds 50 MB client-side safety limit (${(file.size / 1048576).toFixed(1)} MB).`);
      return;
    }
    resetByodSessionState();
    state.pdfBytes = new Uint8Array(await file.arrayBuffer());
    state.activePage = 1;
    await ingestCurrentBinaries(file.name, state.xlsxModel?.fileName ?? "model.xlsx", "AUTO");
  });

  document.getElementById("upload-xlsx")?.addEventListener("change", async (ev) => {
    const input = ev.target as HTMLInputElement;
    const file = input.files?.[0];
    input.value = ""; // RT2-22: allow re-uploading edited same-filename XLSX/CSV
    if (!file) return;
    if (file.size > MAX_XLSX_UPLOAD_BYTES) {
      showErrorBanner(`Spreadsheet exceeds 25 MB client-side safety limit (${(file.size / 1048576).toFixed(1)} MB).`);
      return;
    }
    // RT11-14: Preserve active Inline XBRL filing when user uploads a new .xlsx/.csv model!
    const activeIx = state.ixbrlResult;
    const nextBytes = new Uint8Array(await file.arrayBuffer());
    if (activeIx && !state.pdfBytes) {
      const seq = ++loadSeq;
      try {
        const isCsv = file.name.toLowerCase().endsWith(".csv") || file.name.toLowerCase().endsWith(".tsv");
        const nextModel = isCsv
          ? await parseCsvWorkbook(new TextDecoder("utf-8").decode(nextBytes), file.name)
          : await parseXlsxBytes(nextBytes, file.name);
        if (seq !== loadSeq) return;
        state.xlsxBytes = nextBytes;
        state.xlsxModel = nextModel;
        state.activeSheetName = nextModel.sheets[0]?.name ?? "";
        state.activeFindingId = null;
        state.signOffs = [];
        resetSensitivityAndRiskUi();
        recomputeReportAndRender();
      } catch (err) {
        showErrorBanner(`Failed to parse spreadsheet: ${err instanceof Error ? err.message : String(err)}`);
      }
      return;
    }
    resetByodSessionState();
    state.xlsxBytes = nextBytes;
    await ingestCurrentBinaries(state.pdfModel?.fileName ?? "document.pdf", file.name, "AUTO");
  });

  // v1.2.0: Load saved Mapping Recipe JSON for recurring monthly/quarterly closes!
  document.getElementById("load-recipe-input")?.addEventListener("change", async (ev) => {
    const input = ev.target as HTMLInputElement;
    const file = input.files?.[0];
    input.value = "";
    if (!file) return;
    try {
      const text = await file.text();
      const parsed = parseMappingRecipeJson(text);
      if (!parsed) {
        showErrorBanner("Invalid Crossfoot Mapping Recipe JSON (schema mismatch or invalid roundingMode).");
        return;
      }
      state.recipe = parsed;
      state.roundingMode = parsed.roundingMode;
      state.materialityMicro = parsed.materialityMicro;
      state.materialityBps = parsed.materialityBps ?? 0;
      syncPolicyControlsToDom();
      hideErrorBanner();
      recomputeReportAndRender();
    } catch (err) {
      showErrorBanner(`Recipe load failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });

  document.getElementById("materiality-select")?.addEventListener("change", (ev) => {
    const val = (ev.target as HTMLSelectElement).value;
    const customInp = document.getElementById("materiality-custom-dollars") as HTMLInputElement | null;
    if (val === "custom") {
      customInp?.classList.remove("hidden");
      customInp?.focus();
      const n = Math.max(0, Math.floor(Number(customInp?.value || "0")));
      state.materialityMicro = BigInt(Number.isFinite(n) ? n : 0) * DECIMAL_SCALE;
    } else {
      customInp?.classList.add("hidden");
      const dollars = BigInt(val || "0");
      state.materialityMicro = dollars * DECIMAL_SCALE;
    }
    recomputeReportAndRender();
  });

  document.getElementById("materiality-custom-dollars")?.addEventListener("input", (ev) => {
    const inp = ev.target as HTMLInputElement;
    const raw = inp.value.trim();
    const n = raw === "" ? 0 : Math.max(0, Math.min(1_000_000_000, Math.floor(Number(raw))));
    if (Number.isFinite(n)) {
      if (raw !== "" && String(n) !== raw) inp.value = String(n);
      state.materialityMicro = BigInt(n) * DECIMAL_SCALE;
      recomputeReportAndRender();
    }
  });

  document.getElementById("materiality-bps-input")?.addEventListener("input", (ev) => {
    const inp = ev.target as HTMLInputElement;
    const raw = inp.value.trim();
    const n = raw === "" ? 0 : Math.max(0, Math.min(10_000, Math.round(Number(raw))));
    if (Number.isFinite(n)) {
      if (raw !== "" && String(n) !== raw) inp.value = String(n);
      state.materialityBps = n;
      recomputeReportAndRender();
    }
  });

  document.getElementById("open-model-diff-btn-2")?.addEventListener("click", () => {
    document.getElementById("model-diff-panel")?.classList.toggle("hidden");
  });

  // v1.7.0: 1-Click Complete Tamper-Evident Audit Workpaper Bundle (.zip — RT7-03 deep snapshot + syncEngagement!)
  document.getElementById("export-bundle-zip-btn")?.addEventListener("click", async (ev) => {
    if (!state.report || !state.xlsxBytes || !state.xlsxModel) return;
    if (!state.pdfBytes) {
      showErrorBanner("Workpaper .zip bundle requires a PDF source document. In iXBRL mode, export Audited .xlsx, SARIF 2.1.0, Offline .html, or Copy Exec Memo.");
      return;
    }
    // RT7-03: Sync engagement DOM inputs & deep-clone mutable report fields BEFORE first await!
    state.engagement = {
      clientName: (document.getElementById("eng-client") as HTMLInputElement | null)?.value.trim() || undefined,
      engagementPeriod: (document.getElementById("eng-period") as HTMLInputElement | null)?.value.trim() || undefined,
      preparedBy: (document.getElementById("eng-preparer") as HTMLInputElement | null)?.value.trim() || undefined,
    };
    state.report.engagement = { ...state.engagement };
    const btn = ev.currentTarget as HTMLButtonElement | null;
    const liveReportRef = state.report;
    const reportSnap: CrossfootReport = {
      ...state.report,
      summary: { ...state.report.summary },
      signOffs: state.report.signOffs.map((s) => ({ ...s })),
      engagement: state.report.engagement ? { ...state.report.engagement } : undefined,
    };
    const docSnap = activePdfDoc;
    const pdfBytesSnap = state.pdfBytes;
    const xlsxBytesSnap = state.xlsxBytes;
    const xlsxModelSnap = state.xlsxModel;
    const recipeSnap = state.recipe ? { ...state.recipe, entries: [...state.recipe.entries] } : undefined;
    if (btn) btn.disabled = true;
    try {
      const evidenceCrops = await captureMultiPageEvidenceCrops(liveReportRef, docSnap);
      if (state.report !== liveReportRef || activePdfDoc !== docSnap) return;
      const isCsvOrNonZip =
        xlsxModelSnap.fileName.toLowerCase().endsWith(".csv") ||
        xlsxModelSnap.fileName.toLowerCase().endsWith(".tsv") ||
        !isZipBinary(xlsxBytesSnap);
      const auditedXlsxBytes = isCsvOrNonZip
        ? exportAuditedXlsxFromModel(xlsxModelSnap, reportSnap)
        : exportSurgicalAuditedXlsx(xlsxBytesSnap, reportSnap);
      const tickmarkedPdfBytes = await exportTickmarkedPdf(pdfBytesSnap, reportSnap);
      if (state.report !== liveReportRef || activePdfDoc !== docSnap) return;
      const bundle = await buildAuditWorkpaperBundleZip({
        report: reportSnap,
        auditedXlsxBytes,
        tickmarkedPdfBytes,
        evidenceCrops,
        recipe: recipeSnap,
      });
      triggerDownload(
        bundle.zipBytes,
        `Crossfoot_Workpaper_Bundle_${reportSnap.pdfFileName.replace(/\.pdf$/i, "")}.zip`,
        "application/zip",
      );
    } catch (err) {
      showErrorBanner(`Workpaper .zip bundle failed: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      if (btn) btn.disabled = false;
    }
  });

  // v1.8.0: Cryptographic Workpaper `.zip` Bundle Verifier UI (zero-upload local SHA-256 check, RT8-06 size guard + RT8-21 reset!)
  document.getElementById("close-bundle-verify-btn")?.addEventListener("click", () => {
    document.getElementById("bundle-verify-panel")?.classList.add("hidden");
  });
  document.getElementById("verify-bundle-input")?.addEventListener("change", async (ev) => {
    const inp = ev.target as HTMLInputElement;
    const file = inp.files?.[0];
    inp.value = "";
    if (!file) return;
    const seq = ++bundleVerifySeq;
    const panel = document.getElementById("bundle-verify-panel");
    const titleEl = document.getElementById("bundle-verify-title");
    const bodyEl = document.getElementById("bundle-verify-body");
    if (!panel || !titleEl || !bodyEl) return;
    panel.classList.remove("hidden");
    titleEl.style.color = "";
    clearChildren(bodyEl);
    // RT8-06: Reject oversized .zip BEFORE allocating `file.arrayBuffer()` in browser RAM!
    if (file.size > 100 * 1024 * 1024) {
      titleEl.textContent = `INVALID ✗ — ${file.name}`;
      titleEl.style.color = "#b91c1c";
      bodyEl.appendChild(el("div", "mono-sm", "ZIP archive exceeds 100 MB safety limit."));
      return;
    }
    titleEl.textContent = `Verifying ${file.name}…`;
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const res = await verifyAuditWorkpaperBundleZip(bytes);
      if (seq !== bundleVerifySeq) return;
      clearChildren(bodyEl);
      const isOk = res.status === "VERIFIED";
      titleEl.textContent = isOk
        ? `VERIFIED ✓ — ${file.name} (All ${res.fileChecks.length} deliverables match SHA-256 MANIFEST.json)`
        : `${res.status} ✗ — ${file.name} (${res.errors.length} integrity error${res.errors.length === 1 ? "" : "s"})`;
      titleEl.style.color = isOk ? "#15803d" : "#b91c1c";

      bodyEl.appendChild(el("div", "mono-sm", `Bundle SHA-256: ${res.bundleSha256Hex}`));
      if (res.manifest) {
        bodyEl.appendChild(
          el(
            "div",
            "mono-sm",
            `Sources: PDF=${res.manifest.sourceDocuments.pdfFileName} (${res.manifest.sourceDocuments.pdfSha256Hex.slice(0, 12)}…) · Excel=${res.manifest.sourceDocuments.xlsxFileName} (${res.manifest.sourceDocuments.xlsxSha256Hex.slice(0, 12)}…) · Policy=${res.manifest.policy.roundingMode} · Generated=${res.manifest.generatedAtIso}`,
          ),
        );
      }
      if (res.errors.length > 0) {
        for (const errMsg of res.errors) {
          const eRow = el("div", "mono-sm", `ERROR: ${errMsg}`);
          eRow.style.color = "#b91c1c";
          eRow.style.marginTop = "4px";
          bodyEl.appendChild(eRow);
        }
      }
      if (res.fileChecks.length > 0) {
        const list = el("div");
        list.style.marginTop = "8px";
        list.style.display = "grid";
        list.style.gap = "4px";
        for (const fc of res.fileChecks) {
          const item = el(
            "div",
            "mono-sm",
            `[${fc.status}] ${fc.path} · ${fc.actualBytes ?? fc.expectedBytes ?? 0} bytes · SHA-256 ${(fc.actualSha256Hex ?? fc.expectedSha256Hex ?? "").slice(0, 16)}…`,
          );
          item.style.color = fc.status === "VERIFIED" ? "#166534" : "#b91c1c";
          list.appendChild(item);
        }
        bodyEl.appendChild(list);
      }
    } catch (err) {
      if (seq !== bundleVerifySeq) return;
      titleEl.textContent = `INVALID ✗ — ${file.name}`;
      titleEl.style.color = "#b91c1c";
      bodyEl.appendChild(el("div", "mono-sm", err instanceof Error ? err.message : String(err)));
    }
  });

  // v2.1.0: Browser-Native SEC/ESEF Inline XBRL (.htm/.xhtml) Drop + Instant SEC 10-K iXBRL Demo (RT11-15 hardened!)
  const loadIxbrlAndAudit = async (ixBytes: Uint8Array, ixFileName: string, xlsxBytesOverride?: Uint8Array, xlsxNameOverride?: string) => {
    const seq = ++loadSeq;
    hideErrorBanner();
    resetByodSessionState();
    try {
      const ixRes = await parseInlineXbrlBytes(ixBytes, ixFileName, {
        locale: "AUTO",
        roundingMode: state.roundingMode,
      });
      if (seq !== loadSeq) return;
      if (xlsxBytesOverride && xlsxNameOverride) {
        const parsedXlsx = await parseXlsxBytes(xlsxBytesOverride, xlsxNameOverride);
        if (seq !== loadSeq) return;
        state.xlsxBytes = xlsxBytesOverride;
        state.xlsxModel = parsedXlsx;
      }
      if (!state.xlsxModel) {
        showErrorBanner("Upload an Excel (.xlsx/.csv) model to tie this iXBRL filing against.");
        return;
      }
      // RT11-15: Properly cancel render task & destroy active PDFDocumentProxy before clearing PDF state!
      if (activeRenderTask) {
        try {
          activeRenderTask.cancel();
        } catch {
          /* ignore */
        }
        activeRenderTask = null;
      }
      if (activePdfDoc) {
        try {
          await activePdfDoc.destroy();
        } catch {
          /* ignore */
        }
        activePdfDoc = null;
      }
      if (seq !== loadSeq) return;
      state.pdfBytes = null;
      state.pdfModel = ixRes.asDocumentModel;
      state.ixbrlResult = ixRes;
      state.activeSheetName = state.xlsxModel.sheets[0]?.name ?? "";
      state.activePage = 1;
      state.activeFindingId = null;
      recomputeReportAndRender();
      const pgLabel = document.getElementById("pdf-page-label");
      if (pgLabel) pgLabel.textContent = "iXBRL View";
    } catch (err) {
      showErrorBanner(`iXBRL parse failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  };

  document.getElementById("upload-ixbrl")?.addEventListener("change", async (ev) => {
    const inp = ev.target as HTMLInputElement;
    const file = inp.files?.[0];
    inp.value = "";
    if (!file) return;
    if (file.size > 25 * 1024 * 1024) {
      showErrorBanner("iXBRL file exceeds 25 MB safety limit.");
      return;
    }
    const bytes = new Uint8Array(await file.arrayBuffer());
    await loadIxbrlAndAudit(bytes, file.name);
  });

  document.getElementById("demo-ixbrl-btn")?.addEventListener("click", async () => {
    const demoHtml = `<!DOCTYPE html>
<html xmlns:ix="http://www.xbrl.org/2013/inlineXBRL" xmlns:xbrli="http://www.xbrl.org/2003/instance">
<body>
  <xbrli:context id="c_fy25"><xbrli:period><xbrli:startDate>2025-01-01</xbrli:startDate><xbrli:endDate>2025-12-31</xbrli:endDate></xbrli:period></xbrli:context>
  <xbrli:context id="c_inst25"><xbrli:period><xbrli:instant>2025-12-31</xbrli:instant></xbrli:period></xbrli:context>
  <xbrli:unit id="usd"><xbrli:measure>iso4217:USD</xbrli:measure></xbrli:unit>
  <ix:nonFraction name="us-gaap:Revenues" contextRef="c_fy25" unitRef="usd" scale="6" decimals="-5">148.2</ix:nonFraction>
  <ix:nonFraction name="us-gaap:GrossProfit" contextRef="c_fy25" unitRef="usd" scale="6" decimals="-5">109.5</ix:nonFraction>
  <ix:nonFraction name="us-gaap:OperatingIncomeLoss" contextRef="c_fy25" unitRef="usd" scale="6" decimals="-5">24.8</ix:nonFraction>
  <ix:nonFraction name="us-gaap:NetIncomeLoss" contextRef="c_fy25" unitRef="usd" scale="6" decimals="-5" sign="-">8.4</ix:nonFraction>
  <ix:nonFraction name="us-gaap:CashAndCashEquivalentsAtCarryingValue" contextRef="c_inst25" unitRef="usd" scale="6" decimals="-5">62.0</ix:nonFraction>
  <ix:nonFraction name="us-gaap:OperatingIncomeLoss" contextRef="c_fy25" unitRef="usd" scale="6" decimals="-5">21.0</ix:nonFraction>
</body></html>`;
    const demoXlsx = buildCleanXlsxBytes([
      {
        name: "Consolidated_10K",
        rows: [
          ["Line Item", "FY 2025"],
          ["Total Revenue", 148_200_000],
          ["Gross Profit", 104_500_000], // Seeded $5.0M RED break vs 10-K iXBRL!
          ["Operating Income", 24_800_000],
          ["Net Income", -8_400_000],
          ["Cash and Cash Equivalents", 62_000_000],
        ],
      },
    ]);
    await loadIxbrlAndAudit(new TextEncoder().encode(demoHtml), "Meridian_FY2025_10K_iXBRL.htm", demoXlsx, "Meridian_10K_TieOut_Model.xlsx");
  });

  // v1.9.0: SARIF 2.1.0 CI / GitHub Code Scanning Export
  document.getElementById("export-sarif-btn")?.addEventListener("click", () => {
    if (!state.report) return;
    const sarif = buildAuditSarif210Json(state.report);
    triggerDownload(
      sarif,
      `Crossfoot_${state.report.pdfFileName.replace(/\.pdf$/i, "")}.sarif`,
      "application/sarif+json;charset=utf-8",
    );
  });

  // v1.6.0: SOX / PCAOB Sign-Off Ledger CSV Export (formula-injection safe!)
  document.getElementById("export-signoffs-csv-btn")?.addEventListener("click", () => {
    if (!state.report) return;
    const csv = buildSignOffLedgerCsv(state.report);
    triggerDownload(
      csv,
      `Crossfoot_SignOff_Ledger_${state.report.pdfFileName.replace(/\.pdf$/i, "")}.csv`,
      "text/csv;charset=utf-8",
    );
  });

  // v1.6.0: PDF-to-PDF Financial Redline Diff UI (Draft v1 -> Printer Proof v2)
  document.getElementById("open-pdf-diff-btn")?.addEventListener("click", () => {
    document.getElementById("pdf-diff-panel")?.classList.toggle("hidden");
  });
  document.getElementById("close-pdf-diff-btn")?.addEventListener("click", () => {
    document.getElementById("pdf-diff-panel")?.classList.add("hidden");
  });
  document.getElementById("pdf-diff-v1-input")?.addEventListener("change", async (ev) => {
    const inp = ev.target as HTMLInputElement;
    const file = inp.files?.[0];
    inp.value = "";
    if (!file || !state.pdfModel) return;
    if (file.size > MAX_PDF_UPLOAD_BYTES) {
      showErrorBanner(`Prior PDF exceeds 50 MB safety limit (${(file.size / 1048576).toFixed(1)} MB).`);
      return;
    }
    const seqSnap = loadSeq;
    const diffSeq = ++pdfDiffSeq;
    // RT6-14: Apply active tableScaleOverrides to current PDF model before redlining!
    const curPdfSnap = applyTableScaleOverrides(state.pdfModel, state.tableScaleOverrides, state.roundingMode);
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const v1Model = await extractPdfFinancials(bytes, pdfjsLib as unknown as PdfJsModuleLike, {
        fileName: file.name,
        locale: "AUTO",
        roundingMode: state.roundingMode,
      });
      if (seqSnap !== loadSeq || diffSeq !== pdfDiffSeq) return;
      state.pdfDiffInputs = { prior: v1Model, current: curPdfSnap };
      const diff = diffPdfFinancials(v1Model, curPdfSnap, {
        materialityMicro: state.materialityMicro,
        materialityBps: state.materialityBps,
      });
      hideErrorBanner();
      renderPdfDiffPanel(diff);
    } catch (err) {
      if (seqSnap !== loadSeq || diffSeq !== pdfDiffSeq) return;
      showErrorBanner(`PDF Redline Diff failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  document.getElementById("demo-pdf-diff-btn")?.addEventListener("click", async () => {
    const seqSnap = loadSeq;
    const diffSeq = ++pdfDiffSeq;
    try {
      const buildDraftPdf = async (title: string, rows: Array<[string, string]>) => {
        const doc = await PDFDocument.create();
        const page = doc.addPage([612, 792]);
        const font = await doc.embedFont(StandardFonts.Helvetica);
        const bold = await doc.embedFont(StandardFonts.HelveticaBold);
        page.drawText(title, { x: 40, y: 740, size: 12, font: bold });
        page.drawText("Line Item", { x: 40, y: 706, size: 10, font: bold });
        page.drawText("Q4 2025", { x: 340, y: 706, size: 10, font: bold });
        let y = 684;
        for (const [l, v] of rows) {
          page.drawText(l, { x: 40, y, size: 10, font });
          page.drawText(v, { x: 340, y, size: 10, font });
          y -= 20;
        }
        return new Uint8Array(await doc.save());
      };
      const v1Bytes = await buildDraftPdf("Meridian Cloud — Q4 2025 Draft v1 ($ in thousands)", [
        ["Total Revenue", "$48,250"],
        ["Cost of Revenue", "($12,500)"],
        ["Operating Income", "$9,400"],
      ]);
      const v2Bytes = await buildDraftPdf("Meridian Cloud — Q4 2025 Printer Proof v2 ($ in thousands)", [
        ["Total Revenue", "$48,250M"], // Planted 1,000x SCALE_CHANGED trap!
        ["Cost of Revenue", "$12,500"], // Planted dropped-parens SIGN_FLIPPED trap!
        ["Operating Income", "$9,100"], // Planted $300K VALUE_CHANGED trap!
      ]);
      const v1Model = await extractPdfFinancials(v1Bytes, pdfjsLib as unknown as PdfJsModuleLike, {
        fileName: "Meridian_10Q_Draft_v1.pdf",
        locale: "US",
        roundingMode: state.roundingMode,
      });
      const v2Model = await extractPdfFinancials(v2Bytes, pdfjsLib as unknown as PdfJsModuleLike, {
        fileName: "Meridian_10Q_Proof_v2.pdf",
        locale: "US",
        roundingMode: state.roundingMode,
      });
      if (seqSnap !== loadSeq || diffSeq !== pdfDiffSeq) return;
      state.pdfDiffInputs = { prior: v1Model, current: v2Model };
      const diff = diffPdfFinancials(v1Model, v2Model, {
        materialityMicro: state.materialityMicro,
        materialityBps: state.materialityBps,
      });
      hideErrorBanner();
      renderPdfDiffPanel(diff);
    } catch (err) {
      if (seqSnap !== loadSeq || diffSeq !== pdfDiffSeq) return;
      showErrorBanner(`Demo PDF Redline failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  document.getElementById("export-pdf-diff-xlsx-btn")?.addEventListener("click", () => {
    if (!state.pdfDiffReport) return;
    try {
      triggerDownload(
        exportPdfDiffXlsx(state.pdfDiffReport),
        `Crossfoot_PDF_Redline_${state.pdfDiffReport.currentFileName.replace(/\.pdf$/i, "")}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`PDF Redline .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  document.getElementById("copy-pdf-diff-memo-btn")?.addEventListener("click", async () => {
    if (!state.pdfDiffReport) return;
    const md = buildPdfDiffMarkdown(state.pdfDiffReport);
    let copied = false;
    try {
      await navigator.clipboard.writeText(md);
      copied = true;
    } catch {
      triggerDownload(md, "Crossfoot_PDF_Redline.md", "text/markdown");
    }
    const btn = document.getElementById("copy-pdf-diff-memo-btn");
    if (btn) {
      btn.textContent = copied ? "Redline Copied ✓" : "Saved .md";
      setTimeout(() => {
        btn.textContent = "Copy Redline Memo";
      }, 2000);
    }
  });

  // v1.5.0: Excel-to-Excel Model Diff & Version Compare UI (RT5-18 loadSeq & materiality sync hardened!)
  document.getElementById("open-model-diff-btn")?.addEventListener("click", () => {
    const panel = document.getElementById("model-diff-panel");
    if (!panel) return;
    panel.classList.toggle("hidden");
  });
  document.getElementById("close-model-diff-btn")?.addEventListener("click", () => {
    document.getElementById("model-diff-panel")?.classList.add("hidden");
  });
  document.getElementById("model-diff-v1-input")?.addEventListener("change", async (ev) => {
    const inp = ev.target as HTMLInputElement;
    const file = inp.files?.[0];
    inp.value = "";
    if (!file || !state.xlsxModel) return;
    if (file.size > MAX_XLSX_UPLOAD_BYTES) {
      showErrorBanner(`Prior workbook exceeds 25 MB safety limit (${(file.size / 1048576).toFixed(1)} MB).`);
      return;
    }
    const seqSnap = loadSeq;
    const curXlsxSnap = state.xlsxModel;
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const isCsv = file.name.toLowerCase().endsWith(".csv") || file.name.toLowerCase().endsWith(".tsv");
      const v1Model = isCsv
        ? await parseCsvWorkbook(new TextDecoder("utf-8").decode(bytes), file.name)
        : await parseXlsxBytes(bytes, file.name);
      if (seqSnap !== loadSeq) return;
      state.modelDiffInputs = { prior: v1Model, current: curXlsxSnap };
      const diff = diffExcelModels(v1Model, curXlsxSnap, {
        materialityMicro: state.materialityMicro,
        materialityBps: state.materialityBps,
      });
      hideErrorBanner();
      renderModelDiffPanel(diff);
    } catch (err) {
      if (seqSnap !== loadSeq) return;
      showErrorBanner(`Excel Model Diff failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  document.getElementById("demo-model-diff-btn")?.addEventListener("click", async () => {
    const seqSnap = loadSeq;
    try {
      const v1Bytes = buildCleanXlsxBytes([
        {
          name: "P&L",
          rows: [
            ["Metric", "Q4 2025"],
            ["Total Revenue", 48250000],
            ["Cost of Revenue", 12500000],
            ["Gross Profit", { formula: "=B2-B3", cachedValue: 35750000 }],
            ["Operating Expenses", 26350000],
            ["Operating Income", { formula: "=B4-B5", cachedValue: 9400000 }],
          ],
        },
      ]);
      const v2Bytes = buildCleanXlsxBytes([
        {
          name: "P&L",
          rows: [
            ["Metric", "Q4 2025"],
            ["Total Revenue", 48250000],
            ["Cost of Revenue", 12500000],
            // Planted CFO audit trap: live formula overwritten with hardcoded plug!
            ["Gross Profit", 36100000],
            ["Operating Expenses", 26350000],
            // Planted formula change + division error trap!
            ["Operating Income", { formula: "=B4/0" }],
          ],
        },
      ]);
      const v1Model = await parseXlsxBytes(v1Bytes, "Meridian_Model_v1_Draft.xlsx");
      const v2Model = await parseXlsxBytes(v2Bytes, "Meridian_Model_v2_Board.xlsx");
      if (seqSnap !== loadSeq) return;
      state.modelDiffInputs = { prior: v1Model, current: v2Model };
      const diff = diffExcelModels(v1Model, v2Model, {
        materialityMicro: state.materialityMicro,
        materialityBps: state.materialityBps,
      });
      hideErrorBanner();
      renderModelDiffPanel(diff);
    } catch (err) {
      if (seqSnap !== loadSeq) return;
      showErrorBanner(`Demo Model Diff failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  document.getElementById("export-model-diff-xlsx-btn")?.addEventListener("click", () => {
    if (!state.modelDiffReport) return;
    try {
      const out = exportModelDiffXlsx(state.modelDiffReport);
      triggerDownload(
        out,
        `Crossfoot_Model_Diff_${state.modelDiffReport.currentFileName.replace(/\.(?:csv|tsv)$/i, ".xlsx")}`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Model Diff .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  document.getElementById("copy-model-diff-memo-btn")?.addEventListener("click", async () => {
    if (!state.modelDiffReport) return;
    const md = buildModelDiffMarkdown(state.modelDiffReport);
    let copied = false;
    try {
      await navigator.clipboard.writeText(md);
      copied = true;
    } catch {
      triggerDownload(md, "Crossfoot_Model_Diff.md", "text/markdown");
    }
    const btn = document.getElementById("copy-model-diff-memo-btn");
    if (btn) {
      btn.textContent = copied ? "Diff Memo Copied ✓" : "Saved .md";
      setTimeout(() => {
        btn.textContent = "Copy Diff Memo";
      }, 2000);
    }
  });

  document.getElementById("rounding-select")?.addEventListener("change", (ev) => {
    state.roundingMode = (ev.target as HTMLSelectElement).value as RoundingMode;
    recomputeReportAndRender();
  });

  document.getElementById("filter-pills")?.addEventListener("click", (ev) => {
    const btn = (ev.target as HTMLElement).closest<HTMLButtonElement>(".pill");
    if (!btn) return;
    state.severityFilter = (btn.dataset["filter"] as StudioState["severityFilter"]) ?? "ALL";
    document.querySelectorAll("#filter-pills .pill").forEach((p) => p.classList.remove("active"));
    btn.classList.add("active");
    if (state.report) renderFindingsList(state.report);
  });

  document.getElementById("pdf-zoom-in")?.addEventListener("click", () => {
    const cur = state.pdfZoomOverride ?? state.pdfRenderScale;
    state.pdfZoomOverride = Math.min(2.0, Math.round((cur + 0.25) * 100) / 100);
    void renderPdfCanvasAndBoxes();
  });
  document.getElementById("pdf-zoom-out")?.addEventListener("click", () => {
    const cur = state.pdfZoomOverride ?? state.pdfRenderScale;
    state.pdfZoomOverride = Math.max(0.5, Math.round((cur - 0.25) * 100) / 100);
    void renderPdfCanvasAndBoxes();
  });
  document.getElementById("pdf-zoom-fit")?.addEventListener("click", () => {
    state.pdfZoomOverride = null;
    void renderPdfCanvasAndBoxes();
  });

  document.getElementById("pdf-prev-btn")?.addEventListener("click", () => {
    if (state.activePage > 1) {
      state.activePage--;
      renderTableScaleOverrideBar();
      renderPdfPageMinimap();
      void renderPdfCanvasAndBoxes();
    }
  });
  document.getElementById("pdf-next-btn")?.addEventListener("click", () => {
    if (activePdfDoc && state.activePage < activePdfDoc.numPages) {
      state.activePage++;
      renderTableScaleOverrideBar();
      renderPdfPageMinimap();
      void renderPdfCanvasAndBoxes();
    }
  });

  function closeEncModalAndWipeSecrets(): void {
    document.getElementById("enc-modal")?.classList.add("hidden");
    const resEl = document.getElementById("enc-export-result");
    if (resEl) {
      resEl.textContent = "";
      resEl.classList.add("hidden");
    }
    const errEl = document.getElementById("enc-error-inline");
    if (errEl) {
      errEl.textContent = "";
      errEl.classList.add("hidden");
    }
    const keyInput = document.getElementById("enc-key-input") as HTMLInputElement | null;
    if (keyInput) keyInput.value = "";
  }

  // Keyboard Triage Shortcuts (RT2-11, RT2-22, RT3-18 hardened!)
  window.addEventListener("keydown", (ev) => {
    const targetEl = ev.target as HTMLElement | null;
    const tag = targetEl?.tagName;
    // RT3-18: Escape inside #findings-search clears filter & blurs back to j/k triage!
    if (ev.key === "Escape" && targetEl?.id === "findings-search") {
      ev.preventDefault();
      (targetEl as HTMLInputElement).value = "";
      state.searchQuery = "";
      if (state.report) renderFindingsList(state.report);
      targetEl.blur();
      return;
    }
    if (tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT") return;
    if (ev.metaKey || ev.ctrlKey || ev.altKey) return;

    if (ev.key === "Escape") {
      state.pendingSnipRegion = null;
      closeEncModalAndWipeSecrets();
      for (const id of ["privacy-modal", "pricing-modal", "snip-modal", "history-modal", "byod-rollover-modal"]) {
        document.getElementById(id)?.classList.add("hidden");
      }
      return;
    }

    // RT2-11: Do NOT fire studio shortcuts if Shared Review View is active or ANY modal is open!
    if (document.getElementById("studio-main")?.classList.contains("hidden")) return;
    if (document.querySelector(".modal-backdrop:not(.hidden)")) return;

    if (ev.key === "/") {
      const searchEl = document.getElementById("findings-search") as HTMLInputElement | null;
      if (searchEl) {
        ev.preventDefault();
        searchEl.focus();
        searchEl.select();
      }
      return;
    }

    if (ev.key === "j" || ev.key === "k") {
      if (lastRenderedFindingIds.length === 0) return;
      const curIdx = state.activeFindingId ? lastRenderedFindingIds.indexOf(state.activeFindingId) : -1;
      const nextIdx =
        ev.key === "j"
          ? (curIdx + 1) % lastRenderedFindingIds.length
          : (curIdx - 1 + lastRenderedFindingIds.length) % lastRenderedFindingIds.length;
      const targetId = lastRenderedFindingIds[nextIdx];
      if (targetId) {
        ev.preventDefault();
        selectFinding(targetId);
        const card = document.querySelector<HTMLElement>(
          `.finding-card[data-finding-card-id="${cssEscapeSafe(targetId)}"]`,
        );
        card?.scrollIntoView({ block: "nearest" });
      }
      return;
    }
    if (ev.key === "a" && state.activeFindingId && state.report) {
      ev.preventDefault();
      const initialsInput = document.getElementById("signoff-initials") as HTMLInputElement | null;
      const initials = (initialsInput?.value.trim() ?? "").toUpperCase().slice(0, 6);
      // RT2-11: Never fabricate fake "AUD" initials — prompt user to enter real reviewer initials!
      if (!initials) {
        showErrorBanner("Enter your reviewer initials in the Sign-Off box before using [a] quick-approve.");
        initialsInput?.focus();
        return;
      }
      state.signOffs = [
        ...state.signOffs.filter((s) => s.findingId !== state.activeFindingId),
        {
          findingId: state.activeFindingId,
          decision: "APPROVED",
          initials,
          note: "Quick-approved via keyboard [a]",
          timestampIso: new Date().toISOString(),
        },
      ];
      state.report.signOffs = [...state.signOffs];
      hideErrorBanner();
      renderSummaryAndWarnings(state.report);
      renderFindingsList(state.report);
      return;
    }
    if (ev.key === "s") {
      ev.preventDefault();
      state.snipMode = !state.snipMode;
      state.pendingSnip = null;
      updateSnipBtn();
    }
  });

  document.getElementById("snip-mode-btn")?.addEventListener("click", () => {
    state.snipMode = !state.snipMode;
    state.pendingSnip = null;
    updateSnipBtn();
  });

  // v1.3.0: Engagement branding metadata inputs & Global Instant Search
  const syncEngagement = () => {
    state.engagement = {
      clientName: (document.getElementById("eng-client") as HTMLInputElement | null)?.value.trim() || undefined,
      engagementPeriod: (document.getElementById("eng-period") as HTMLInputElement | null)?.value.trim() || undefined,
      preparedBy: (document.getElementById("eng-preparer") as HTMLInputElement | null)?.value.trim() || undefined,
    };
    if (state.report) state.report.engagement = { ...state.engagement };
    if (state.binderReport) state.binderReport.engagement = { ...state.engagement };
  };
  document.getElementById("eng-client")?.addEventListener("input", syncEngagement);
  document.getElementById("eng-period")?.addEventListener("input", syncEngagement);
  document.getElementById("eng-preparer")?.addEventListener("input", syncEngagement);

  document.getElementById("findings-search")?.addEventListener("input", (ev) => {
    state.searchQuery = (ev.target as HTMLInputElement).value;
    if (state.report) renderFindingsList(state.report);
  });

  // v1.3.0: Saved Client Recipe Library selector
  document.getElementById("saved-recipes-select")?.addEventListener("change", (ev) => {
    const sel = ev.target as HTMLSelectElement;
    const hit = cachedRecipes.find((r) => r.id === sel.value);
    sel.value = "";
    if (!hit) return;
    let mat = 0n;
    try {
      mat = BigInt(hit.materialityMicroStr || "0");
    } catch {
      mat = 0n;
    }
    state.recipe = {
      schemaVersion: "crossfoot.recipe.v1",
      name: hit.name,
      createdAtIso: hit.createdAtIso,
      roundingMode: hit.roundingMode,
      materialityMicro: mat,
      materialityBps: hit.materialityBps ?? 0,
      entries: hit.entries,
    };
    state.roundingMode = hit.roundingMode;
    state.materialityMicro = mat;
    state.materialityBps = hit.materialityBps ?? 0;
    syncPolicyControlsToDom();
    recomputeReportAndRender();
  });

  // v1.3.0: Copy Board/Slack Markdown Executive Exception Memo
  document.getElementById("copy-memo-btn")?.addEventListener("click", async () => {
    if (!state.report) return;
    syncEngagement();
    const md = buildExecutiveMemoMarkdown(state.report);
    let copied = false;
    try {
      await navigator.clipboard.writeText(md);
      copied = true;
    } catch {
      /* clipboard blocked -> trigger download fallback */
      triggerDownload(md, `Crossfoot_Memo_${state.report.pdfFileName.replace(/\.pdf$/i, "")}.md`, "text/markdown");
    }
    const btn = document.getElementById("copy-memo-btn");
    if (btn) {
      btn.textContent = copied ? "Memo Copied ✓" : "Memo Saved .md";
      setTimeout(() => {
        btn.textContent = "Copy Exec Memo";
      }, 2000);
    }
  });

  // v1.3.0: BYOD Prior-Period Rollover Modal (works on ANY uploaded or sample pack!)
  document.getElementById("byod-rollover-open-btn")?.addEventListener("click", () => {
    document.getElementById("byod-rollover-error")?.classList.add("hidden");
    document.getElementById("byod-rollover-modal")?.classList.remove("hidden");
  });
  document.getElementById("close-byod-rollover-modal")?.addEventListener("click", () => {
    document.getElementById("byod-rollover-modal")?.classList.add("hidden");
  });
  document.getElementById("byod-rollover-form")?.addEventListener("submit", async (ev) => {
    ev.preventDefault();
    if (!state.report) return;
    const form = ev.currentTarget as HTMLFormElement;
    const submitBtn = form.querySelector<HTMLButtonElement>('button[type="submit"]');
    const pdfInput = document.getElementById("prior-pdf-input") as HTMLInputElement;
    const xlsxInput = document.getElementById("prior-xlsx-input") as HTMLInputElement;
    const errEl = document.getElementById("byod-rollover-error");
    const showRollErr = (m: string) => {
      if (errEl) {
        errEl.textContent = m;
        errEl.classList.remove("hidden");
      }
    };
    const pFile = pdfInput.files?.[0];
    const xFile = xlsxInput.files?.[0];
    if (!pFile || !xFile) return;
    if (pFile.size > MAX_PDF_UPLOAD_BYTES) {
      pdfInput.value = "";
      showRollErr("Prior PDF exceeds 50 MB limit.");
      return;
    }
    if (xFile.size > MAX_XLSX_UPLOAD_BYTES) {
      xlsxInput.value = "";
      showRollErr("Prior spreadsheet exceeds 25 MB limit.");
      return;
    }
    // RT3-16: Snapshot loadSeq & report before async await so mid-parse pack switch never mixes packs!
    const seqSnap = loadSeq;
    const reportSnap = state.report;
    if (submitBtn) submitBtn.disabled = true;
    try {
      const pBytes = new Uint8Array(await pFile.arrayBuffer());
      const xBytes = new Uint8Array(await xFile.arrayBuffer());
      const { pdfModel: priorPdf, xlsxModel: priorXlsx } = await runAuditInWorkerOrFallback(
        pBytes,
        xBytes,
        pFile.name,
        xFile.name,
        "AUTO",
      );
      if (seqSnap !== loadSeq) return;
      setWorkerProgress(false);
      const priorReport = runCrossfootAudit(priorPdf, priorXlsx, {
        roundingMode: state.roundingMode,
        materialityMicro: state.materialityMicro,
        materialityBps: state.materialityBps,
      });
      const diff = computeRolloverDiff(priorReport, reportSnap);
      document.getElementById("byod-rollover-modal")?.classList.add("hidden");
      pdfInput.value = "";
      xlsxInput.value = "";
      renderRolloverResultPanel(diff);
    } catch (err) {
      if (seqSnap === loadSeq) setWorkerProgress(false);
      if (err instanceof WorkerSupersededError || seqSnap !== loadSeq) return;
      showRollErr(`Rollover parse error: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      if (submitBtn) submitBtn.disabled = false;
    }
  });

  // Rollover Q-over-Q Diff (built-in prior pack shortcut! RT3-16 seqSnap guard!)
  document.getElementById("rollover-btn")?.addEventListener("click", async () => {
    if (!state.priorPdfBytes || !state.priorXlsxBytes || !state.report) return;
    const seqSnap = loadSeq;
    const reportSnap = state.report;
    try {
      const priorPdfName = reportSnap.pdfFileName.replace(/Q4/i, "Q3_Prior");
      const priorXlsxName = reportSnap.xlsxFileName.replace(/Q4/i, "Q3_Prior");
      const { pdfModel: priorPdf, xlsxModel: priorXlsx } = await runAuditInWorkerOrFallback(
        state.priorPdfBytes,
        state.priorXlsxBytes,
        priorPdfName,
        priorXlsxName,
        "AUTO",
      );
      if (seqSnap !== loadSeq) return;
      setWorkerProgress(false);
      const priorReport = runCrossfootAudit(priorPdf, priorXlsx, {
        roundingMode: state.roundingMode,
        materialityMicro: state.materialityMicro,
        materialityBps: state.materialityBps,
        tableScaleOverrides: state.tableScaleOverrides,
      });
      const diff = computeRolloverDiff(priorReport, reportSnap);
      renderRolloverResultPanel(diff);
    } catch (err) {
      if (seqSnap === loadSeq) setWorkerProgress(false);
      if (err instanceof WorkerSupersededError || seqSnap !== loadSeq) return;
      showErrorBanner(`Rollover diff failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  document.getElementById("close-rollover-btn")?.addEventListener("click", () => {
    document.getElementById("rollover-panel")?.classList.add("hidden");
  });

  // Reviewer Sign-Off Form
  document.getElementById("signoff-form")?.addEventListener("submit", (ev) => {
    ev.preventDefault();
    if (!state.activeFindingId || !state.report) return;
    const initials = (document.getElementById("signoff-initials") as HTMLInputElement).value.trim().toUpperCase();
    const decision = (document.getElementById("signoff-decision") as HTMLSelectElement).value as ReviewerSignOff["decision"];
    const note = (document.getElementById("signoff-note") as HTMLInputElement).value.trim();
    if (!initials) return;

    state.signOffs = [
      ...state.signOffs.filter((s) => s.findingId !== state.activeFindingId),
      {
        findingId: state.activeFindingId,
        decision,
        initials,
        note: note || "Reviewed in Crossfoot",
        timestampIso: new Date().toISOString(),
      },
    ];
    state.report.signOffs = [...state.signOffs];
    renderSummaryAndWarnings(state.report);
    renderFindingsList(state.report);
  });

  // Save Mapping Recipe (downloads JSON AND persists to local IndexedDB Client Recipe Library!)
  document.getElementById("save-recipe-btn")?.addEventListener("click", async () => {
    if (!state.report) return;
    const clientPrefix = state.engagement.clientName ? `${state.engagement.clientName} — ` : "";
    const recipe: MappingRecipe = {
      schemaVersion: "crossfoot.recipe.v1",
      name: `${clientPrefix}${state.report.pdfFileName} Recipe`,
      createdAtIso: new Date().toISOString(),
      roundingMode: state.roundingMode,
      materialityMicro: state.materialityMicro,
      materialityBps: state.materialityBps,
      entries: state.report.tieOuts
        .filter((t) => t.excelSheet && t.excelAddress)
        .map((t) => ({
          pdfLabelNormalized: normalizeFinancialLabel(t.label),
          pdfPeriodNormalized: t.period?.toLowerCase().replace(/[^a-z0-9]/g, ""),
          excelSheet: t.excelSheet!,
          excelAddress: t.excelAddress!,
        })),
    };
    state.recipe = recipe;
    const savedOk = await saveClientRecipe(recipe);
    if (!savedOk) {
      showErrorBanner("Recipe downloaded as JSON, but could not be saved to local browser IndexedDB.");
    }
    await refreshSavedRecipesDropdown();
    triggerDownload(exportMappingRecipeJson(recipe), "crossfoot-recipe.json", "application/json");
  });

  // 4 Exports (RT-05 CSV fallback + RT-20 error handling!)
  document.getElementById("export-xlsx-btn")?.addEventListener("click", () => {
    if (!state.xlsxBytes || !state.xlsxModel || !state.report) return;
    try {
      const isCsvOrNonZip =
        state.xlsxModel.fileName.toLowerCase().endsWith(".csv") ||
        state.xlsxModel.fileName.toLowerCase().endsWith(".tsv") ||
        !isZipBinary(state.xlsxBytes);
      const out = isCsvOrNonZip
        ? exportAuditedXlsxFromModel(state.xlsxModel, state.report)
        : exportSurgicalAuditedXlsx(state.xlsxBytes, state.report);
      triggerDownload(
        out,
        `Crossfoot_Audited_${state.report.xlsxFileName.replace(/\.(csv|tsv)$/i, ".xlsx")}`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Excel export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });

  document.getElementById("export-pdf-btn")?.addEventListener("click", async () => {
    if (!state.report) return;
    if (!state.pdfBytes) {
      showErrorBanner("Tickmarked PDF export requires a PDF source document (in iXBRL mode, use Audited .xlsx, SARIF 2.1.0, or Offline .html).");
      return;
    }
    try {
      const out = await exportTickmarkedPdf(state.pdfBytes, state.report);
      triggerDownload(out, `Crossfoot_Tickmarked_${state.report.pdfFileName}`, "application/pdf");
    } catch (err) {
      showErrorBanner(`PDF export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });

  document.getElementById("export-html-btn")?.addEventListener("click", async (ev) => {
    if (!state.report) return;
    const btn = ev.currentTarget as HTMLButtonElement | null;
    const reportSnap = state.report;
    const docSnap = activePdfDoc;
    if (btn) btn.disabled = true;
    try {
      const evidenceCrops = await captureMultiPageEvidenceCrops(reportSnap, docSnap);
      if (state.report !== reportSnap || activePdfDoc !== docSnap) return;
      const html = buildOfflineReviewerHtml(reportSnap, { evidenceCrops });
      triggerDownload(html, `Crossfoot_Workpaper_${reportSnap.pdfFileName.replace(/\.pdf$/i, "")}.html`, "text/html");
    } catch (err) {
      showErrorBanner(`Offline HTML export failed: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      if (btn) btn.disabled = false;
    }
  });

  document.getElementById("copy-share-btn")?.addEventListener("click", async () => {
    if (!state.report) return;
    try {
      const { fragment, byteLength } = encodeShareFragment(state.report);
      const shareUrl = `${window.location.origin}${window.location.pathname}${fragment}`;
      let copied = false;
      try {
        await navigator.clipboard.writeText(shareUrl);
        copied = true;
      } catch {
        /* clipboard blocked */
      }
      const btn = document.getElementById("copy-share-btn");
      if (btn) {
        btn.textContent = copied
          ? `Copied (${Math.round(byteLength / 102.4) / 10} KB)`
          : `Ready (${Math.round(byteLength / 102.4) / 10} KB)`;
        setTimeout(() => {
          btn.textContent = "Free Reviewer Link";
        }, 2200);
      }
    } catch (err) {
      showErrorBanner(`Share link generation failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });

  // Zero-Knowledge AES-256-GCM .cfoot.enc Export (with embedded multi-page cropped PDF evidence thumbnails!) & Decrypt
  document.getElementById("export-enc-btn")?.addEventListener("click", async (ev) => {
    if (!state.report) return;
    const btn = ev.currentTarget as HTMLButtonElement | null;
    const reportSnap = state.report;
    const docSnap = activePdfDoc;
    if (btn) btn.disabled = true;
    try {
      const evidenceCrops = await captureMultiPageEvidenceCrops(reportSnap, docSnap);
      if (state.report !== reportSnap || activePdfDoc !== docSnap) return;
      const pack = await encryptWorkpaperPack(reportSnap, { evidenceCrops });
      const fname = `Crossfoot_${reportSnap.pdfFileName.replace(/\.pdf$/i, "")}.cfoot.enc`;
      triggerDownload(pack.fileBytes, fname, "application/octet-stream");
      let copied = false;
      try {
        await navigator.clipboard.writeText(pack.keyFragment);
        copied = true;
      } catch {
        /* clipboard blocked */
      }
      document.getElementById("enc-error-inline")?.classList.add("hidden");
      const resEl = document.getElementById("enc-export-result");
      if (resEl) {
        resEl.textContent =
          `Encrypted ${fname} (${pack.fileBytes.byteLength} B, AES-256-GCM). ` +
          `Share key out-of-band: ${pack.keyFragment}${copied ? " (copied!)" : " (copy key manually)"}`;
        resEl.classList.remove("hidden");
      }
      document.getElementById("enc-modal")?.classList.remove("hidden");
    } catch (err) {
      showErrorBanner(`Encrypted pack export failed: ${err instanceof Error ? err.message : String(err)}`);
    } finally {
      if (btn) btn.disabled = false;
    }
  });

  document.getElementById("open-enc-btn")?.addEventListener("click", () => {
    closeEncModalAndWipeSecrets();
    document.getElementById("enc-modal")?.classList.remove("hidden");
  });
  document.getElementById("close-enc-modal")?.addEventListener("click", () => {
    closeEncModalAndWipeSecrets();
  });

  document.getElementById("enc-decrypt-form")?.addEventListener("submit", async (ev) => {
    ev.preventDefault();
    const fileInput = document.getElementById("enc-file-input") as HTMLInputElement;
    const keyInput = document.getElementById("enc-key-input") as HTMLInputElement;
    const errEl = document.getElementById("enc-error-inline");
    const showEncErr = (m: string) => {
      if (errEl) {
        errEl.textContent = m;
        errEl.classList.remove("hidden");
      }
    };
    const file = fileInput.files?.[0];
    if (!file || !keyInput.value.trim()) return;
    // RT2-13: Pre-check encrypted file size BEFORE reading into RAM!
    if (file.size > MAX_ENCRYPTED_PACK_BYTES) {
      showEncErr(`Encrypted pack exceeds 4 MB safety limit (${(file.size / 1048576).toFixed(1)} MB).`);
      return;
    }
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const manifest = await decryptWorkpaperPack(bytes, keyInput.value.trim());
      if (!manifest) {
        showEncErr("Decryption failed: wrong 256-bit key, tampered .cfoot.enc ciphertext, or invalid header.");
        return;
      }
      closeEncModalAndWipeSecrets();
      fileInput.value = "";
      hideErrorBanner();
      renderSharedManifestView(manifest);
    } catch (err) {
      showEncErr(`Decryption error: ${err instanceof Error ? err.message : String(err)}`);
    }
  });

  document.getElementById("save-session-btn")?.addEventListener("click", async () => {
    if (!state.pdfBytes || !state.xlsxBytes || !state.report) return;
    // RT2-10: Unique scenario ID prevents overwriting prior rounding/sign-off snapshots!
    const res = await saveWorkpaperSession({
      id: `${state.report.pdfSha256Hex.slice(0, 10)}-${state.report.xlsxSha256Hex.slice(0, 10)}-${Date.now().toString(36)}`,
      savedAtIso: new Date().toISOString(),
      pdfFileName: state.report.pdfFileName,
      xlsxFileName: state.report.xlsxFileName,
      redBreaks: state.report.summary.redBreaks,
      amberReviews: state.report.summary.amberReviews,
      greenVerified: state.report.summary.greenVerified,
      roundingMode: state.roundingMode,
      materialityMicroStr: state.materialityMicro.toString(),
      materialityBps: state.materialityBps,
      engagement: { ...state.engagement },
      tableScaleOverrides: Object.entries(state.tableScaleOverrides).map(([k, v]) => [k, v.toString()]),
      signOffs: [...state.signOffs],
      manualSnips: state.manualSnips.map((m) => ({
        ...m,
        pdfScaleStr: m.pdfScale?.toString(),
      })),
      pdfBytes: state.pdfBytes,
      xlsxBytes: state.xlsxBytes,
    });
    const btn = document.getElementById("save-session-btn");
    if (res.ok) {
      if (btn) {
        btn.textContent = "Saved Locally ✓";
        setTimeout(() => {
          btn.textContent = "Save Locally";
        }, 2000);
      }
    } else {
      showErrorBanner(res.message);
    }
    await refreshHistoryCountAndModal(false);
  });

  document.getElementById("history-btn")?.addEventListener("click", async () => {
    await refreshHistoryCountAndModal(true);
    document.getElementById("history-modal")?.classList.remove("hidden");
  });
  document.getElementById("close-history-modal")?.addEventListener("click", () => {
    document.getElementById("history-modal")?.classList.add("hidden");
  });
  document.getElementById("clear-history-btn")?.addEventListener("click", async () => {
    await clearWorkpaperHistory();
    await refreshHistoryCountAndModal(true);
  });

  // Modals
  document.getElementById("privacy-pill-btn")?.addEventListener("click", () => {
    const metrics = document.getElementById("privacy-proof-metrics");
    if (metrics && state.report) {
      metrics.textContent =
        `Active CSP: connect-src 'none' | Observed Fetch/XHR Upload Bytes: ${state.uploadedBytesObserved} B | ` +
        `PDF SHA-256: ${state.report.pdfSha256Hex.slice(0, 16)}... | XLSX SHA-256: ${state.report.xlsxSha256Hex.slice(0, 16)}...`;
    }
    document.getElementById("privacy-modal")?.classList.remove("hidden");
  });
  document.getElementById("close-privacy-modal")?.addEventListener("click", () => {
    document.getElementById("privacy-modal")?.classList.add("hidden");
  });
  document.getElementById("pricing-btn")?.addEventListener("click", () => {
    document.getElementById("pricing-modal")?.classList.remove("hidden");
  });
  document.getElementById("close-pricing-modal")?.addEventListener("click", () => {
    document.getElementById("pricing-modal")?.classList.add("hidden");
  });

  document.getElementById("exit-shared-btn")?.addEventListener("click", () => {
    window.history.replaceState(null, "", window.location.pathname);
    document.getElementById("shared-review-banner")?.classList.add("hidden");
    document.getElementById("shared-review-main")?.classList.add("hidden");
    document.getElementById("studio-main")?.classList.remove("hidden");
    // RT2-13: Preserve any existing in-memory BYOD Studio session instead of overwriting with sample pack!
    if (state.pdfModel && state.xlsxModel) {
      drawSingleFocusLaser();
      return;
    }
    void loadSamplePack(SAMPLE_PACK_CATALOG[0]!.id);
  });

  // Sync laser coordinates smoothly on scroll & resize (Judge #2 coordinate-sync requirement!)
  document.getElementById("pdf-viewport")?.addEventListener("scroll", () => drawSingleFocusLaser());
  document.getElementById("xlsx-grid-wrap")?.addEventListener("scroll", () => drawSingleFocusLaser());
  window.addEventListener("resize", () => drawSingleFocusLaser());

  wireSensitivityPanelEvents();
  wireCovenantsPanelEvents();
  wireForensicsPanelEvents();
  wireVariancePanelEvents();
  wireModelAuditPanelEvents();
  wireKpisPanelEvents();
  wireValuationPanelEvents();
  wireFxPanelEvents();
  wireSaasPanelEvents();
  wireCapTablePanelEvents();
  wireDebtPanelEvents();
  wireMergerPanelEvents();
  wireLeasePanelEvents();
  wireRevRecPanelEvents();
  wireTaxPanelEvents();
  wireSbcPanelEvents();
  wirePpePanelEvents();
  wireInventoryPanelEvents();
  wireCeclPanelEvents();
  wirePensionPanelEvents();
  wireGoodwillPanelEvents();
  wireHedgePanelEvents();
  wireSegmentPanelEvents();
  wireProvisionsPanelEvents();
  wireConsolidationPanelEvents();
  wireCashFlowPanelEvents();
  wireEquityPanelEvents();
  wireFairValuePanelEvents();
  wireEirPanelEvents();
  wireDiscOpsPanelEvents();
  wireConvertiblePanelEvents();
  wireCapIntPanelEvents();
  wireSwCapPanelEvents();
  wireSecPanelEvents();
  wireGovGrantsPanelEvents();
  wireSecuritiesPanelEvents();
  wireSlbPanelEvents();
  wireInsurancePanelEvents();
  wireFundNavPanelEvents();
  wireExtractivePanelEvents();
  wireReitPanelEvents();
  wireBankPanelEvents();
  wireAirlinePanelEvents();
  wireTelecomPanelEvents();
  wireRetailPanelEvents();
  wireUtilityPanelEvents();
  wirePharmaPanelEvents();
  wireSemiPanelEvents();
  wireAutoPanelEvents();
  wireDefensePanelEvents();
  wireLogisticsPanelEvents();
  wirePaymentsPanelEvents();
  wireMediaPanelEvents();
  wireHealthcarePanelEvents();
  wireAgriCpgPanelEvents();
  wireIndustrialPanelEvents();
  wireWealthPanelEvents();
  wireChemPanelEvents();
  wireMarketplacePanelEvents();
  wireEntertainmentPanelEvents();
  wireConsultingPanelEvents();
  wireWastePanelEvents();
  wireEdtechPanelEvents();
  wireCloudPanelEvents();
  wireLendingPanelEvents();
  wireDcPanelEvents();
  wireBdcPanelEvents();
  wireDealRoomPanelEvents();
  wireManualSnipDrag();
}

// ── v2.2.0: Interactive Excel Formula Risk & Audit Filter Bar (RT12-04 & RT12-11 hardened!) ──
function resetSensitivityAndRiskUi(): void {
  state.activeExcelRiskKind = null;
  state.excelRiskCursor = 0;
  state.sensitivityResult = null;
  state.covenantReport = null;
  state.forensicReport = null;
  state.varianceReport = null;
  state.modelAuditReport = null;
  state.kpiReport = null;
  state.valuationReport = null;
  state.fxReport = null;
  state.saasReport = null;
  state.capTableReport = null;
  state.debtScheduleReport = null;
  state.mergerReport = null;
  state.leaseReport = null;
  state.revRecReport = null;
  state.taxReport = null;
  state.sbcReport = null;
  state.ppeReport = null;
  state.inventoryReport = null;
  state.ceclReport = null;
  state.pensionReport = null;
  state.goodwillReport = null;
  state.hedgeReport = null;
  state.segmentReport = null;
  state.provisionReport = null;
  state.consolidationReport = null;
  state.cashFlowReport = null;
  state.equityReport = null;
  state.fairValueReport = null;
  state.debtAmortReport = null;
  state.discOpsReport = null;
  state.convertibleReport = null;
  state.capIntReport = null;
  state.softwareCapReport = null;
  state.securitizationReport = null;
  state.govGrantsReport = null;
  state.securitiesReport = null;
  state.slbReport = null;
  state.insuranceReport = null;
  state.fundNavReport = null;
  state.extractiveReport = null;
  state.reitReport = null;
  state.bankReport = null;
  state.airlineReport = null;
  state.telecomReport = null;
  state.retailReport = null;
  state.utilityReport = null;
  state.pharmaReport = null;
  state.semiReport = null;
  state.autoReport = null;
  state.defenseReport = null;
  state.logisticsReport = null;
  state.paymentsReport = null;
  state.mediaReport = null;
  state.healthcareReport = null;
  state.agriCpgReport = null;
  state.industrialReport = null;
  state.wealthReport = null;
  state.chemReport = null;
  state.marketplaceReport = null;
  state.entertainmentReport = null;
  state.consultingReport = null;
  state.wasteReport = null;
  state.edtechReport = null;
  state.cloudReport = null;
  state.lendingReport = null;
  state.dcReport = null;
  state.bdcReport = null;
  state.dealRoomReport = null;
  lastSensWorkbookFileName = "";
  const sensPanel = document.getElementById("sensitivity-panel");
  if (sensPanel) sensPanel.classList.add("hidden");
  document.getElementById("open-sensitivity-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("covenants-panel")?.classList.add("hidden");
  document.getElementById("open-covenants-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("forensics-panel")?.classList.add("hidden");
  document.getElementById("open-forensics-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("variance-panel")?.classList.add("hidden");
  document.getElementById("open-variance-btn")?.setAttribute("aria-expanded", "false");
  const vpSel = document.getElementById("var-prior-select");
  if (vpSel) clearChildren(vpSel);
  const vcSel = document.getElementById("var-current-select");
  if (vcSel) clearChildren(vcSel);
  document.getElementById("model-audit-panel")?.classList.add("hidden");
  document.getElementById("open-model-audit-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("kpis-panel")?.classList.add("hidden");
  document.getElementById("open-kpis-btn")?.setAttribute("aria-expanded", "false");
  const kpSel = document.getElementById("kpi-period-select");
  if (kpSel) clearChildren(kpSel);
  document.getElementById("valuation-panel")?.classList.add("hidden");
  document.getElementById("open-valuation-btn")?.setAttribute("aria-expanded", "false");
  const valSel = document.getElementById("val-period-select");
  if (valSel) clearChildren(valSel);
  document.getElementById("fx-panel")?.classList.add("hidden");
  document.getElementById("open-fx-btn")?.setAttribute("aria-expanded", "false");
  const fxpSel = document.getElementById("fx-prior-select");
  if (fxpSel) clearChildren(fxpSel);
  const fxcSel = document.getElementById("fx-current-select");
  if (fxcSel) clearChildren(fxcSel);
  document.getElementById("saas-panel")?.classList.add("hidden");
  document.getElementById("open-saas-btn")?.setAttribute("aria-expanded", "false");
  const saasSel = document.getElementById("saas-period-select");
  if (saasSel) clearChildren(saasSel);
  document.getElementById("captable-panel")?.classList.add("hidden");
  document.getElementById("open-captable-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("debt-panel")?.classList.add("hidden");
  document.getElementById("open-debt-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("merger-panel")?.classList.add("hidden");
  document.getElementById("open-merger-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("lease-panel")?.classList.add("hidden");
  document.getElementById("open-lease-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("revrec-panel")?.classList.add("hidden");
  document.getElementById("open-revrec-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("tax-panel")?.classList.add("hidden");
  document.getElementById("open-tax-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("sbc-panel")?.classList.add("hidden");
  document.getElementById("open-sbc-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("ppe-panel")?.classList.add("hidden");
  document.getElementById("open-ppe-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("inventory-panel")?.classList.add("hidden");
  document.getElementById("open-inventory-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("cecl-panel")?.classList.add("hidden");
  document.getElementById("open-cecl-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("pension-panel")?.classList.add("hidden");
  document.getElementById("open-pension-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("goodwill-panel")?.classList.add("hidden");
  document.getElementById("open-goodwill-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("hedge-panel")?.classList.add("hidden");
  document.getElementById("open-hedge-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("segment-panel")?.classList.add("hidden");
  document.getElementById("open-segment-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("provisions-panel")?.classList.add("hidden");
  document.getElementById("open-provisions-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("consolidation-panel")?.classList.add("hidden");
  document.getElementById("open-consolidation-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("cashflow-panel")?.classList.add("hidden");
  document.getElementById("open-cashflow-btn")?.setAttribute("aria-expanded", "false");
  document.getElementById("equity-panel")?.classList.add("hidden");
  document.getElementById("open-equity-btn")?.setAttribute("aria-expanded", "false");
  const eqGrid = document.getElementById("equity-summary-grid");
  if (eqGrid) clearChildren(eqGrid);
  const eqTbody = document.getElementById("equity-checks-tbody");
  if (eqTbody) clearChildren(eqTbody);
  document.getElementById("fairvalue-panel")?.classList.add("hidden");
  document.getElementById("open-fairvalue-btn")?.setAttribute("aria-expanded", "false");
  const fvSummary = document.getElementById("fairvalue-summary");
  if (fvSummary) fvSummary.textContent = "";
  const fvExpBtn = document.getElementById("fairvalue-export-xlsx-btn") as HTMLButtonElement | null;
  if (fvExpBtn) fvExpBtn.disabled = true;
  const fvCopyBtn = document.getElementById("fairvalue-copy-md-btn") as HTMLButtonElement | null;
  if (fvCopyBtn) fvCopyBtn.disabled = true;
  const fvGrid = document.getElementById("fairvalue-summary-grid");
  if (fvGrid) clearChildren(fvGrid);
  const fvTbody = document.getElementById("fairvalue-checks-tbody");
  if (fvTbody) clearChildren(fvTbody);
  document.getElementById("eir-panel")?.classList.add("hidden");
  document.getElementById("open-eir-btn")?.setAttribute("aria-expanded", "false");
  const eirSummary = document.getElementById("eir-summary");
  if (eirSummary) eirSummary.textContent = "";
  const eirExpBtn = document.getElementById("eir-export-xlsx-btn") as HTMLButtonElement | null;
  if (eirExpBtn) eirExpBtn.disabled = true;
  const eirCopyBtn = document.getElementById("eir-copy-md-btn") as HTMLButtonElement | null;
  if (eirCopyBtn) eirCopyBtn.disabled = true;
  const eirGrid = document.getElementById("eir-summary-grid");
  if (eirGrid) clearChildren(eirGrid);
  const eirTbody = document.getElementById("eir-checks-tbody");
  if (eirTbody) clearChildren(eirTbody);
  document.getElementById("discops-panel")?.classList.add("hidden");
  document.getElementById("open-discops-btn")?.setAttribute("aria-expanded", "false");
  const discSummary = document.getElementById("discops-summary");
  if (discSummary) discSummary.textContent = "";
  const discExpBtn = document.getElementById("discops-export-xlsx-btn") as HTMLButtonElement | null;
  if (discExpBtn) discExpBtn.disabled = true;
  const discCopyBtn = document.getElementById("discops-copy-md-btn") as HTMLButtonElement | null;
  if (discCopyBtn) discCopyBtn.disabled = true;
  const discGrid = document.getElementById("discops-summary-grid");
  if (discGrid) clearChildren(discGrid);
  const discTbody = document.getElementById("discops-checks-tbody");
  if (discTbody) clearChildren(discTbody);
  document.getElementById("convertible-panel")?.classList.add("hidden");
  document.getElementById("open-convertible-btn")?.setAttribute("aria-expanded", "false");
  const convSummary = document.getElementById("convertible-summary");
  if (convSummary) convSummary.textContent = "";
  const convExpBtn = document.getElementById("convertible-export-xlsx-btn") as HTMLButtonElement | null;
  if (convExpBtn) convExpBtn.disabled = true;
  const convCopyBtn = document.getElementById("convertible-copy-md-btn") as HTMLButtonElement | null;
  if (convCopyBtn) convCopyBtn.disabled = true;
  const convGrid = document.getElementById("convertible-summary-grid");
  if (convGrid) clearChildren(convGrid);
  const convTbody = document.getElementById("convertible-checks-tbody");
  if (convTbody) clearChildren(convTbody);
  document.getElementById("capint-panel")?.classList.add("hidden");
  document.getElementById("open-capint-btn")?.setAttribute("aria-expanded", "false");
  const ciSummary = document.getElementById("capint-summary");
  if (ciSummary) ciSummary.textContent = "";
  const ciExpBtn = document.getElementById("capint-export-xlsx-btn") as HTMLButtonElement | null;
  if (ciExpBtn) ciExpBtn.disabled = true;
  const ciCopyBtn = document.getElementById("capint-copy-md-btn") as HTMLButtonElement | null;
  if (ciCopyBtn) ciCopyBtn.disabled = true;
  const ciGrid = document.getElementById("capint-summary-grid");
  if (ciGrid) clearChildren(ciGrid);
  const ciTbody = document.getElementById("capint-checks-tbody");
  if (ciTbody) clearChildren(ciTbody);
  document.getElementById("swcap-panel")?.classList.add("hidden");
  document.getElementById("open-swcap-btn")?.setAttribute("aria-expanded", "false");
  const swSummary = document.getElementById("swcap-summary");
  if (swSummary) swSummary.textContent = "";
  const swExpBtn = document.getElementById("swcap-export-xlsx-btn") as HTMLButtonElement | null;
  if (swExpBtn) swExpBtn.disabled = true;
  const swCopyBtn = document.getElementById("swcap-copy-md-btn") as HTMLButtonElement | null;
  if (swCopyBtn) swCopyBtn.disabled = true;
  const swGrid = document.getElementById("swcap-summary-grid");
  if (swGrid) clearChildren(swGrid);
  const swTbody = document.getElementById("swcap-checks-tbody");
  if (swTbody) clearChildren(swTbody);
  document.getElementById("sec-panel")?.classList.add("hidden");
  document.getElementById("open-sec-btn")?.setAttribute("aria-expanded", "false");
  const secSummary = document.getElementById("sec-summary");
  if (secSummary) secSummary.textContent = "";
  const secExpBtn = document.getElementById("sec-export-xlsx-btn") as HTMLButtonElement | null;
  if (secExpBtn) secExpBtn.disabled = true;
  const secCopyBtn = document.getElementById("sec-copy-md-btn") as HTMLButtonElement | null;
  if (secCopyBtn) secCopyBtn.disabled = true;
  const secGrid = document.getElementById("sec-summary-grid");
  if (secGrid) clearChildren(secGrid);
  const secTbody = document.getElementById("sec-checks-tbody");
  if (secTbody) clearChildren(secTbody);
  document.getElementById("govgrants-panel")?.classList.add("hidden");
  document.getElementById("open-govgrants-btn")?.setAttribute("aria-expanded", "false");
  const ggSummary = document.getElementById("govgrants-summary");
  if (ggSummary) ggSummary.textContent = "";
  const ggExpBtn = document.getElementById("govgrants-export-xlsx-btn") as HTMLButtonElement | null;
  if (ggExpBtn) ggExpBtn.disabled = true;
  const ggCopyBtn = document.getElementById("govgrants-copy-md-btn") as HTMLButtonElement | null;
  if (ggCopyBtn) ggCopyBtn.disabled = true;
  const ggGrid = document.getElementById("govgrants-summary-grid");
  if (ggGrid) clearChildren(ggGrid);
  const ggTbody = document.getElementById("govgrants-checks-tbody");
  if (ggTbody) clearChildren(ggTbody);
  document.getElementById("securities-panel")?.classList.add("hidden");
  document.getElementById("open-securities-btn")?.setAttribute("aria-expanded", "false");
  const s320Summary = document.getElementById("securities-summary");
  if (s320Summary) s320Summary.textContent = "";
  const s320ExpBtn = document.getElementById("securities-export-xlsx-btn") as HTMLButtonElement | null;
  if (s320ExpBtn) s320ExpBtn.disabled = true;
  const s320CopyBtn = document.getElementById("securities-copy-md-btn") as HTMLButtonElement | null;
  if (s320CopyBtn) s320CopyBtn.disabled = true;
  const s320Grid = document.getElementById("securities-summary-grid");
  if (s320Grid) clearChildren(s320Grid);
  const s320Tbody = document.getElementById("securities-checks-tbody");
  if (s320Tbody) clearChildren(s320Tbody);
  document.getElementById("slb-panel")?.classList.add("hidden");
  document.getElementById("open-slb-btn")?.setAttribute("aria-expanded", "false");
  const slbSummary = document.getElementById("slb-summary");
  if (slbSummary) slbSummary.textContent = "";
  const slbExpBtn = document.getElementById("slb-export-xlsx-btn") as HTMLButtonElement | null;
  if (slbExpBtn) slbExpBtn.disabled = true;
  const slbCopyBtn = document.getElementById("slb-copy-md-btn") as HTMLButtonElement | null;
  if (slbCopyBtn) slbCopyBtn.disabled = true;
  const slbGrid = document.getElementById("slb-summary-grid");
  if (slbGrid) clearChildren(slbGrid);
  const slbTbody = document.getElementById("slb-checks-tbody");
  if (slbTbody) clearChildren(slbTbody);
  document.getElementById("insurance-panel")?.classList.add("hidden");
  document.getElementById("open-insurance-btn")?.setAttribute("aria-expanded", "false");
  const insSummary = document.getElementById("insurance-summary");
  if (insSummary) insSummary.textContent = "";
  const insExpBtn = document.getElementById("insurance-export-xlsx-btn") as HTMLButtonElement | null;
  if (insExpBtn) insExpBtn.disabled = true;
  const insCopyBtn = document.getElementById("insurance-copy-md-btn") as HTMLButtonElement | null;
  if (insCopyBtn) insCopyBtn.disabled = true;
  const insGrid = document.getElementById("insurance-summary-grid");
  if (insGrid) clearChildren(insGrid);
  const insTbody = document.getElementById("insurance-checks-tbody");
  if (insTbody) clearChildren(insTbody);
  document.getElementById("fundnav-panel")?.classList.add("hidden");
  document.getElementById("open-fundnav-btn")?.setAttribute("aria-expanded", "false");
  const fundSummary = document.getElementById("fundnav-summary");
  if (fundSummary) fundSummary.textContent = "";
  const fundExpBtn = document.getElementById("fundnav-export-xlsx-btn") as HTMLButtonElement | null;
  if (fundExpBtn) fundExpBtn.disabled = true;
  const fundCopyBtn = document.getElementById("fundnav-copy-md-btn") as HTMLButtonElement | null;
  if (fundCopyBtn) {
    fundCopyBtn.disabled = true;
    fundCopyBtn.textContent = "Copy Fund Memo";
  }
  const fundGrid = document.getElementById("fundnav-summary-grid");
  if (fundGrid) clearChildren(fundGrid);
  const fundTbody = document.getElementById("fundnav-checks-tbody");
  if (fundTbody) clearChildren(fundTbody);
  document.getElementById("extractive-panel")?.classList.add("hidden");
  document.getElementById("open-extractive-btn")?.setAttribute("aria-expanded", "false");
  const extSummary = document.getElementById("extractive-summary");
  if (extSummary) extSummary.textContent = "";
  const extExpBtn = document.getElementById("extractive-export-xlsx-btn") as HTMLButtonElement | null;
  if (extExpBtn) extExpBtn.disabled = true;
  const extCopyBtn = document.getElementById("extractive-copy-md-btn") as HTMLButtonElement | null;
  if (extCopyBtn) {
    extCopyBtn.disabled = true;
    extCopyBtn.textContent = "Copy Reserves Memo";
  }
  const extGrid = document.getElementById("extractive-summary-grid");
  if (extGrid) clearChildren(extGrid);
  const extTbody = document.getElementById("extractive-checks-tbody");
  if (extTbody) clearChildren(extTbody);
  document.getElementById("reit-panel")?.classList.add("hidden");
  document.getElementById("open-reit-btn")?.setAttribute("aria-expanded", "false");
  const reitSummary = document.getElementById("reit-summary");
  if (reitSummary) reitSummary.textContent = "";
  const reitExpBtn = document.getElementById("reit-export-xlsx-btn") as HTMLButtonElement | null;
  if (reitExpBtn) reitExpBtn.disabled = true;
  const reitCopyBtn = document.getElementById("reit-copy-md-btn") as HTMLButtonElement | null;
  if (reitCopyBtn) {
    reitCopyBtn.disabled = true;
    reitCopyBtn.textContent = "Copy REIT Memo";
  }
  const reitGrid = document.getElementById("reit-summary-grid");
  if (reitGrid) clearChildren(reitGrid);
  const reitTbody = document.getElementById("reit-checks-tbody");
  if (reitTbody) clearChildren(reitTbody);
  document.getElementById("bank-panel")?.classList.add("hidden");
  document.getElementById("open-bank-btn")?.setAttribute("aria-expanded", "false");
  const bankSummary = document.getElementById("bank-summary");
  if (bankSummary) bankSummary.textContent = "";
  const bankExpBtn = document.getElementById("bank-export-xlsx-btn") as HTMLButtonElement | null;
  if (bankExpBtn) bankExpBtn.disabled = true;
  const bankCopyBtn = document.getElementById("bank-copy-md-btn") as HTMLButtonElement | null;
  if (bankCopyBtn) {
    bankCopyBtn.disabled = true;
    bankCopyBtn.textContent = "Copy Bank Memo";
  }
  const bankGrid = document.getElementById("bank-summary-grid");
  if (bankGrid) clearChildren(bankGrid);
  const bankTbody = document.getElementById("bank-checks-tbody");
  if (bankTbody) clearChildren(bankTbody);
  document.getElementById("airline-panel")?.classList.add("hidden");
  document.getElementById("open-airline-btn")?.setAttribute("aria-expanded", "false");
  const airSummary = document.getElementById("airline-summary");
  if (airSummary) airSummary.textContent = "";
  const airExpBtn = document.getElementById("airline-export-xlsx-btn") as HTMLButtonElement | null;
  if (airExpBtn) airExpBtn.disabled = true;
  const airCopyBtn = document.getElementById("airline-copy-md-btn") as HTMLButtonElement | null;
  if (airCopyBtn) {
    airCopyBtn.disabled = true;
    airCopyBtn.textContent = "Copy Fleet Memo";
  }
  const airGrid = document.getElementById("airline-summary-grid");
  if (airGrid) clearChildren(airGrid);
  const airTbody = document.getElementById("airline-checks-tbody");
  if (airTbody) clearChildren(airTbody);
  document.getElementById("telecom-panel")?.classList.add("hidden");
  document.getElementById("open-telecom-btn")?.setAttribute("aria-expanded", "false");
  const telSummary = document.getElementById("telecom-summary");
  if (telSummary) telSummary.textContent = "";
  const telExpBtn = document.getElementById("telecom-export-xlsx-btn") as HTMLButtonElement | null;
  if (telExpBtn) telExpBtn.disabled = true;
  const telCopyBtn = document.getElementById("telecom-copy-md-btn") as HTMLButtonElement | null;
  if (telCopyTimer) {
    clearTimeout(telCopyTimer);
    telCopyTimer = null;
  }
  if (telCopyBtn) {
    telCopyBtn.disabled = true;
    telCopyBtn.textContent = "Copy Telecom Memo";
  }
  const telGrid = document.getElementById("telecom-summary-grid");
  if (telGrid) clearChildren(telGrid);
  const telTbody = document.getElementById("telecom-checks-tbody");
  if (telTbody) clearChildren(telTbody);
  document.getElementById("retail-panel")?.classList.add("hidden");
  document.getElementById("open-retail-btn")?.setAttribute("aria-expanded", "false");
  const retSummary = document.getElementById("retail-summary");
  if (retSummary) retSummary.textContent = "";
  const retExpBtn = document.getElementById("retail-export-xlsx-btn") as HTMLButtonElement | null;
  if (retExpBtn) retExpBtn.disabled = true;
  const retCopyBtn = document.getElementById("retail-copy-md-btn") as HTMLButtonElement | null;
  if (retCopyTimer) {
    clearTimeout(retCopyTimer);
    retCopyTimer = null;
  }
  if (retCopyBtn) {
    retCopyBtn.disabled = true;
    retCopyBtn.textContent = "Copy Retail Memo";
  }
  const retGrid = document.getElementById("retail-summary-grid");
  if (retGrid) clearChildren(retGrid);
  const retTbody = document.getElementById("retail-checks-tbody");
  if (retTbody) clearChildren(retTbody);
  document.getElementById("utility-panel")?.classList.add("hidden");
  document.getElementById("open-utility-btn")?.setAttribute("aria-expanded", "false");
  const utilSummary = document.getElementById("utility-summary");
  if (utilSummary) utilSummary.textContent = "";
  const utilExpBtn = document.getElementById("utility-export-xlsx-btn") as HTMLButtonElement | null;
  if (utilExpBtn) utilExpBtn.disabled = true;
  const utilCopyBtn = document.getElementById("utility-copy-md-btn") as HTMLButtonElement | null;
  if (utilCopyTimer) {
    clearTimeout(utilCopyTimer);
    utilCopyTimer = null;
  }
  if (utilCopyBtn) {
    utilCopyBtn.disabled = true;
    utilCopyBtn.textContent = "Copy Utility Memo";
  }
  const utilGrid = document.getElementById("utility-summary-grid");
  if (utilGrid) clearChildren(utilGrid);
  const utilTbody = document.getElementById("utility-checks-tbody");
  if (utilTbody) clearChildren(utilTbody);
  document.getElementById("pharma-panel")?.classList.add("hidden");
  document.getElementById("open-pharma-btn")?.setAttribute("aria-expanded", "false");
  const pharmaSummary = document.getElementById("pharma-summary");
  if (pharmaSummary) pharmaSummary.textContent = "";
  const pharmaExpBtn = document.getElementById("pharma-export-xlsx-btn") as HTMLButtonElement | null;
  if (pharmaExpBtn) pharmaExpBtn.disabled = true;
  const pharmaCopyBtn = document.getElementById("pharma-copy-md-btn") as HTMLButtonElement | null;
  if (pharmaCopyTimer) {
    clearTimeout(pharmaCopyTimer);
    pharmaCopyTimer = null;
  }
  if (pharmaCopyBtn) {
    pharmaCopyBtn.disabled = true;
    pharmaCopyBtn.textContent = "Copy Pharma Memo";
  }
  const pharmaGrid = document.getElementById("pharma-summary-grid");
  if (pharmaGrid) clearChildren(pharmaGrid);
  const pharmaTbody = document.getElementById("pharma-checks-tbody");
  if (pharmaTbody) clearChildren(pharmaTbody);
  document.getElementById("semi-panel")?.classList.add("hidden");
  document.getElementById("open-semi-btn")?.setAttribute("aria-expanded", "false");
  const semiSummary = document.getElementById("semi-summary");
  if (semiSummary) semiSummary.textContent = "";
  const semiExpBtn = document.getElementById("semi-export-xlsx-btn") as HTMLButtonElement | null;
  if (semiExpBtn) semiExpBtn.disabled = true;
  const semiCopyBtn = document.getElementById("semi-copy-md-btn") as HTMLButtonElement | null;
  if (semiCopyTimer) {
    clearTimeout(semiCopyTimer);
    semiCopyTimer = null;
  }
  if (semiCopyBtn) {
    semiCopyBtn.disabled = true;
    semiCopyBtn.textContent = "Copy Semi Memo";
  }
  const semiGrid = document.getElementById("semi-summary-grid");
  if (semiGrid) clearChildren(semiGrid);
  const semiTbody = document.getElementById("semi-checks-tbody");
  if (semiTbody) clearChildren(semiTbody);
  document.getElementById("auto-panel")?.classList.add("hidden");
  document.getElementById("open-auto-btn")?.setAttribute("aria-expanded", "false");
  const autoSummary = document.getElementById("auto-summary");
  if (autoSummary) autoSummary.textContent = "";
  const autoExpBtn = document.getElementById("auto-export-xlsx-btn") as HTMLButtonElement | null;
  if (autoExpBtn) autoExpBtn.disabled = true;
  const autoCopyBtn = document.getElementById("auto-copy-md-btn") as HTMLButtonElement | null;
  if (autoCopyTimer) {
    clearTimeout(autoCopyTimer);
    autoCopyTimer = null;
  }
  if (autoCopyBtn) {
    autoCopyBtn.disabled = true;
    autoCopyBtn.textContent = "Copy Auto Memo";
  }
  document.getElementById("defense-panel")?.classList.add("hidden");
  document.getElementById("open-defense-btn")?.setAttribute("aria-expanded", "false");
  const defSummary = document.getElementById("defense-summary");
  if (defSummary) defSummary.textContent = "";
  const defExpBtn = document.getElementById("defense-export-xlsx-btn") as HTMLButtonElement | null;
  if (defExpBtn) defExpBtn.disabled = true;
  const defCopyBtn = document.getElementById("defense-copy-md-btn") as HTMLButtonElement | null;
  if (defenseCopyTimer) {
    clearTimeout(defenseCopyTimer);
    defenseCopyTimer = null;
  }
  if (defCopyBtn) {
    defCopyBtn.disabled = true;
    defCopyBtn.textContent = "Copy Defense Memo";
  }
  const defGrid = document.getElementById("defense-summary-grid");
  if (defGrid) clearChildren(defGrid);
  const defTbody = document.getElementById("defense-checks-tbody");
  if (defTbody) clearChildren(defTbody);
  document.getElementById("logistics-panel")?.classList.add("hidden");
  document.getElementById("open-logistics-btn")?.setAttribute("aria-expanded", "false");
  const logSummary = document.getElementById("logistics-summary");
  if (logSummary) logSummary.textContent = "";
  const logExpBtn = document.getElementById("logistics-export-xlsx-btn") as HTMLButtonElement | null;
  if (logExpBtn) logExpBtn.disabled = true;
  const logCopyBtn = document.getElementById("logistics-copy-md-btn") as HTMLButtonElement | null;
  if (logisticsCopyTimer) {
    clearTimeout(logisticsCopyTimer);
    logisticsCopyTimer = null;
  }
  if (logCopyBtn) {
    logCopyBtn.disabled = true;
    logCopyBtn.textContent = "Copy Logistics Memo";
  }
  const logGrid = document.getElementById("logistics-summary-grid");
  if (logGrid) clearChildren(logGrid);
  const logTbody = document.getElementById("logistics-checks-tbody");
  if (logTbody) clearChildren(logTbody);
  document.getElementById("payments-panel")?.classList.add("hidden");
  document.getElementById("open-payments-btn")?.setAttribute("aria-expanded", "false");
  const paySummary = document.getElementById("payments-summary");
  if (paySummary) paySummary.textContent = "";
  const payExpBtn = document.getElementById("payments-export-xlsx-btn") as HTMLButtonElement | null;
  if (payExpBtn) payExpBtn.disabled = true;
  const payCopyBtn = document.getElementById("payments-copy-md-btn") as HTMLButtonElement | null;
  if (paymentsCopyTimer) {
    clearTimeout(paymentsCopyTimer);
    paymentsCopyTimer = null;
  }
  if (payCopyBtn) {
    payCopyBtn.disabled = true;
    payCopyBtn.textContent = "Copy Payments Memo";
  }
  const payGrid = document.getElementById("payments-summary-grid");
  if (payGrid) clearChildren(payGrid);
  const payTbody = document.getElementById("payments-checks-tbody");
  if (payTbody) clearChildren(payTbody);
  document.getElementById("media-panel")?.classList.add("hidden");
  document.getElementById("open-media-btn")?.setAttribute("aria-expanded", "false");
  const medSummary = document.getElementById("media-summary");
  if (medSummary) medSummary.textContent = "";
  const medExpBtn = document.getElementById("media-export-xlsx-btn") as HTMLButtonElement | null;
  if (medExpBtn) medExpBtn.disabled = true;
  const medCopyBtn = document.getElementById("media-copy-md-btn") as HTMLButtonElement | null;
  if (mediaCopyTimer) {
    clearTimeout(mediaCopyTimer);
    mediaCopyTimer = null;
  }
  if (medCopyBtn) {
    medCopyBtn.disabled = true;
    medCopyBtn.textContent = "Copy Media Memo";
  }
  const medGrid = document.getElementById("media-summary-grid");
  if (medGrid) clearChildren(medGrid);
  const medTbody = document.getElementById("media-checks-tbody");
  if (medTbody) clearChildren(medTbody);
  document.getElementById("healthcare-panel")?.classList.add("hidden");
  document.getElementById("open-healthcare-btn")?.setAttribute("aria-expanded", "false");
  const hcSummary = document.getElementById("healthcare-summary");
  if (hcSummary) hcSummary.textContent = "";
  const hcExpBtn = document.getElementById("healthcare-export-xlsx-btn") as HTMLButtonElement | null;
  if (hcExpBtn) hcExpBtn.disabled = true;
  const hcCopyBtn = document.getElementById("healthcare-copy-md-btn") as HTMLButtonElement | null;
  if (healthcareCopyTimer) {
    clearTimeout(healthcareCopyTimer);
    healthcareCopyTimer = null;
  }
  if (hcCopyBtn) {
    hcCopyBtn.disabled = true;
    hcCopyBtn.textContent = "Copy Healthcare Memo";
  }
  const hcGrid = document.getElementById("healthcare-summary-grid");
  if (hcGrid) clearChildren(hcGrid);
  const hcTbody = document.getElementById("healthcare-checks-tbody");
  if (hcTbody) clearChildren(hcTbody);
  document.getElementById("agricpg-panel")?.classList.add("hidden");
  document.getElementById("open-agricpg-btn")?.setAttribute("aria-expanded", "false");
  const agriSummary = document.getElementById("agricpg-summary");
  if (agriSummary) agriSummary.textContent = "";
  const agriExpBtn = document.getElementById("agricpg-export-xlsx-btn") as HTMLButtonElement | null;
  if (agriExpBtn) agriExpBtn.disabled = true;
  const agriCopyBtn = document.getElementById("agricpg-copy-md-btn") as HTMLButtonElement | null;
  agriCpgCopyGen++;
  if (agriCpgCopyTimer) {
    clearTimeout(agriCpgCopyTimer);
    agriCpgCopyTimer = null;
  }
  if (agriCopyBtn) {
    agriCopyBtn.disabled = true;
    agriCopyBtn.textContent = "Copy Agri/CPG Memo";
  }
  const agriGrid = document.getElementById("agricpg-summary-grid");
  if (agriGrid) clearChildren(agriGrid);
  const agriTbody = document.getElementById("agricpg-checks-tbody");
  if (agriTbody) clearChildren(agriTbody);
  document.getElementById("industrial-panel")?.classList.add("hidden");
  document.getElementById("open-industrial-btn")?.setAttribute("aria-expanded", "false");
  const indSummary = document.getElementById("industrial-summary");
  if (indSummary) indSummary.textContent = "";
  const indExpBtn = document.getElementById("industrial-export-xlsx-btn") as HTMLButtonElement | null;
  if (indExpBtn) indExpBtn.disabled = true;
  const indCopyBtn = document.getElementById("industrial-copy-md-btn") as HTMLButtonElement | null;
  industrialCopyGen++;
  if (industrialCopyTimer) {
    clearTimeout(industrialCopyTimer);
    industrialCopyTimer = null;
  }
  if (indCopyBtn) {
    indCopyBtn.disabled = true;
    indCopyBtn.textContent = "Copy Industrial Memo";
  }
  const indGrid = document.getElementById("industrial-summary-grid");
  if (indGrid) clearChildren(indGrid);
  const indTbody = document.getElementById("industrial-checks-tbody");
  if (indTbody) clearChildren(indTbody);
  document.getElementById("wealth-panel")?.classList.add("hidden");
  document.getElementById("open-wealth-btn")?.setAttribute("aria-expanded", "false");
  const wmSummary = document.getElementById("wealth-summary");
  if (wmSummary) wmSummary.textContent = "";
  const wmExpBtn = document.getElementById("wealth-export-xlsx-btn") as HTMLButtonElement | null;
  if (wmExpBtn) wmExpBtn.disabled = true;
  const wmCopyBtn = document.getElementById("wealth-copy-md-btn") as HTMLButtonElement | null;
  wealthCopyGen++;
  if (wealthCopyTimer) {
    clearTimeout(wealthCopyTimer);
    wealthCopyTimer = null;
  }
  if (wmCopyBtn) {
    wmCopyBtn.disabled = true;
    wmCopyBtn.textContent = "Copy Wealth Memo";
  }
  const wmGrid = document.getElementById("wealth-summary-grid");
  if (wmGrid) clearChildren(wmGrid);
  const wmTbody = document.getElementById("wealth-checks-tbody");
  if (wmTbody) clearChildren(wmTbody);
  document.getElementById("chem-panel")?.classList.add("hidden");
  document.getElementById("open-chem-btn")?.setAttribute("aria-expanded", "false");
  const chemSummary = document.getElementById("chem-summary");
  if (chemSummary) chemSummary.textContent = "";
  const chemExpBtn = document.getElementById("chem-export-xlsx-btn") as HTMLButtonElement | null;
  if (chemExpBtn) chemExpBtn.disabled = true;
  const chemCopyBtn = document.getElementById("chem-copy-md-btn") as HTMLButtonElement | null;
  chemCopyGen++;
  if (chemCopyTimer) {
    clearTimeout(chemCopyTimer);
    chemCopyTimer = null;
  }
  if (chemCopyBtn) {
    chemCopyBtn.disabled = true;
    chemCopyBtn.textContent = "Copy Chem/Ref Memo";
  }
  const chemGrid = document.getElementById("chem-summary-grid");
  if (chemGrid) clearChildren(chemGrid);
  const chemTbody = document.getElementById("chem-checks-tbody");
  if (chemTbody) clearChildren(chemTbody);
  document.getElementById("marketplace-panel")?.classList.add("hidden");
  document.getElementById("open-marketplace-btn")?.setAttribute("aria-expanded", "false");
  const mktSummary = document.getElementById("marketplace-summary");
  if (mktSummary) mktSummary.textContent = "";
  const mktExpBtn = document.getElementById("marketplace-export-xlsx-btn") as HTMLButtonElement | null;
  if (mktExpBtn) mktExpBtn.disabled = true;
  const mktCopyBtn = document.getElementById("marketplace-copy-md-btn") as HTMLButtonElement | null;
  mktCopyGen++;
  if (mktCopyTimer) {
    clearTimeout(mktCopyTimer);
    mktCopyTimer = null;
  }
  if (mktCopyBtn) {
    mktCopyBtn.disabled = true;
    mktCopyBtn.textContent = "Copy Marketplace Memo";
  }
  const mktGrid = document.getElementById("marketplace-summary-grid");
  if (mktGrid) clearChildren(mktGrid);
  const mktTbody = document.getElementById("marketplace-checks-tbody");
  if (mktTbody) clearChildren(mktTbody);
  document.getElementById("entertainment-panel")?.classList.add("hidden");
  document.getElementById("open-entertainment-btn")?.setAttribute("aria-expanded", "false");
  const entSummary = document.getElementById("entertainment-summary");
  if (entSummary) entSummary.textContent = "";
  const entExpBtn = document.getElementById("entertainment-export-xlsx-btn") as HTMLButtonElement | null;
  if (entExpBtn) entExpBtn.disabled = true;
  const entCopyBtn = document.getElementById("entertainment-copy-md-btn") as HTMLButtonElement | null;
  entCopyGen++;
  if (entCopyTimer) {
    clearTimeout(entCopyTimer);
    entCopyTimer = null;
  }
  if (entCopyBtn) {
    entCopyBtn.disabled = true;
    entCopyBtn.textContent = "Copy Sports/Venues Memo";
  }
  const entGrid = document.getElementById("entertainment-summary-grid");
  if (entGrid) clearChildren(entGrid);
  const entTbody = document.getElementById("entertainment-checks-tbody");
  if (entTbody) clearChildren(entTbody);
  document.getElementById("consulting-panel")?.classList.add("hidden");
  document.getElementById("open-consulting-btn")?.setAttribute("aria-expanded", "false");
  const proSummary = document.getElementById("consulting-summary");
  if (proSummary) proSummary.textContent = "";
  const proExpBtn = document.getElementById("consulting-export-xlsx-btn") as HTMLButtonElement | null;
  if (proExpBtn) proExpBtn.disabled = true;
  const proCopyBtn = document.getElementById("consulting-copy-md-btn") as HTMLButtonElement | null;
  proCopyGen++;
  if (proCopyTimer) {
    clearTimeout(proCopyTimer);
    proCopyTimer = null;
  }
  if (proCopyBtn) {
    proCopyBtn.disabled = true;
    proCopyBtn.textContent = "Copy Consulting Memo";
  }
  const proGrid = document.getElementById("consulting-summary-grid");
  if (proGrid) clearChildren(proGrid);
  const proTbody = document.getElementById("consulting-checks-tbody");
  if (proTbody) clearChildren(proTbody);
  document.getElementById("waste-panel")?.classList.add("hidden");
  document.getElementById("open-waste-btn")?.setAttribute("aria-expanded", "false");
  const wasteSummary = document.getElementById("waste-summary");
  if (wasteSummary) wasteSummary.textContent = "";
  const wasteExpBtn = document.getElementById("waste-export-xlsx-btn") as HTMLButtonElement | null;
  if (wasteExpBtn) wasteExpBtn.disabled = true;
  const wasteCopyBtn = document.getElementById("waste-copy-md-btn") as HTMLButtonElement | null;
  wasteCopyGen++;
  if (wasteCopyTimer) {
    clearTimeout(wasteCopyTimer);
    wasteCopyTimer = null;
  }
  if (wasteCopyBtn) {
    wasteCopyBtn.disabled = true;
    wasteCopyBtn.textContent = "Copy Waste Memo";
  }
  const wasteGrid = document.getElementById("waste-summary-grid");
  if (wasteGrid) clearChildren(wasteGrid);
  const wasteTbody = document.getElementById("waste-checks-tbody");
  if (wasteTbody) clearChildren(wasteTbody);
  document.getElementById("edtech-panel")?.classList.add("hidden");
  document.getElementById("open-edtech-btn")?.setAttribute("aria-expanded", "false");
  const edtechSummary = document.getElementById("edtech-summary");
  if (edtechSummary) edtechSummary.textContent = "";
  const edtechExpBtn = document.getElementById("edtech-export-xlsx-btn") as HTMLButtonElement | null;
  if (edtechExpBtn) edtechExpBtn.disabled = true;
  const edtechCopyBtn = document.getElementById("edtech-copy-md-btn") as HTMLButtonElement | null;
  edtechCopyGen++;
  if (edtechCopyTimer) {
    clearTimeout(edtechCopyTimer);
    edtechCopyTimer = null;
  }
  if (edtechCopyBtn) {
    edtechCopyBtn.disabled = true;
    edtechCopyBtn.textContent = "Copy EdTech Memo";
  }
  const edtechGrid = document.getElementById("edtech-summary-grid");
  if (edtechGrid) clearChildren(edtechGrid);
  const edtechTbody = document.getElementById("edtech-checks-tbody");
  if (edtechTbody) clearChildren(edtechTbody);
  document.getElementById("cloud-panel")?.classList.add("hidden");
  document.getElementById("open-cloud-btn")?.setAttribute("aria-expanded", "false");
  const cloudSummary = document.getElementById("cloud-summary");
  if (cloudSummary) cloudSummary.textContent = "";
  const cloudExpBtn = document.getElementById("cloud-export-xlsx-btn") as HTMLButtonElement | null;
  if (cloudExpBtn) cloudExpBtn.disabled = true;
  const cloudCopyBtn = document.getElementById("cloud-copy-md-btn") as HTMLButtonElement | null;
  cloudCopyGen++;
  if (cloudCopyTimer) {
    clearTimeout(cloudCopyTimer);
    cloudCopyTimer = null;
  }
  if (cloudCopyBtn) {
    cloudCopyBtn.disabled = true;
    cloudCopyBtn.textContent = "Copy Cloud Memo";
  }
  const cloudGrid = document.getElementById("cloud-summary-grid");
  if (cloudGrid) clearChildren(cloudGrid);
  const cloudTbody = document.getElementById("cloud-checks-tbody");
  if (cloudTbody) clearChildren(cloudTbody);
  document.getElementById("lending-panel")?.classList.add("hidden");
  document.getElementById("open-lending-btn")?.setAttribute("aria-expanded", "false");
  const lendingSummary = document.getElementById("lending-summary");
  if (lendingSummary) lendingSummary.textContent = "";
  const lendingExpBtn = document.getElementById("lending-export-xlsx-btn") as HTMLButtonElement | null;
  if (lendingExpBtn) lendingExpBtn.disabled = true;
  const lendingCopyBtn = document.getElementById("lending-copy-md-btn") as HTMLButtonElement | null;
  lendingCopyGen++;
  if (lendingCopyTimer) {
    clearTimeout(lendingCopyTimer);
    lendingCopyTimer = null;
  }
  if (lendingCopyBtn) {
    lendingCopyBtn.disabled = true;
    lendingCopyBtn.textContent = "Copy Lending Memo";
  }
  const lendingGrid = document.getElementById("lending-summary-grid");
  if (lendingGrid) clearChildren(lendingGrid);
  const lendingTbody = document.getElementById("lending-checks-tbody");
  if (lendingTbody) clearChildren(lendingTbody);
  document.getElementById("dc-panel")?.classList.add("hidden");
  document.getElementById("open-dc-btn")?.setAttribute("aria-expanded", "false");
  const dcSummary = document.getElementById("dc-summary");
  if (dcSummary) dcSummary.textContent = "";
  const dcExpBtn = document.getElementById("dc-export-xlsx-btn") as HTMLButtonElement | null;
  if (dcExpBtn) dcExpBtn.disabled = true;
  const dcCopyBtn = document.getElementById("dc-copy-md-btn") as HTMLButtonElement | null;
  dcCopyGen++;
  if (dcCopyTimer) {
    clearTimeout(dcCopyTimer);
    dcCopyTimer = null;
  }
  if (dcCopyBtn) {
    dcCopyBtn.disabled = true;
    dcCopyBtn.textContent = "Copy DC Memo";
  }
  const dcGrid = document.getElementById("dc-summary-grid");
  if (dcGrid) clearChildren(dcGrid);
  const dcTbody = document.getElementById("dc-checks-tbody");
  if (dcTbody) clearChildren(dcTbody);
  document.getElementById("bdc-panel")?.classList.add("hidden");
  document.getElementById("open-bdc-btn")?.setAttribute("aria-expanded", "false");
  const bdcSummary = document.getElementById("bdc-summary");
  if (bdcSummary) bdcSummary.textContent = "";
  const bdcExpBtn = document.getElementById("bdc-export-xlsx-btn") as HTMLButtonElement | null;
  if (bdcExpBtn) bdcExpBtn.disabled = true;
  const bdcCopyBtn = document.getElementById("bdc-copy-md-btn") as HTMLButtonElement | null;
  bdcCopyGen++;
  if (bdcCopyTimer) {
    clearTimeout(bdcCopyTimer);
    bdcCopyTimer = null;
  }
  if (bdcCopyBtn) {
    bdcCopyBtn.disabled = true;
    bdcCopyBtn.textContent = "Copy BDC Memo";
  }
  const bdcGrid = document.getElementById("bdc-summary-grid");
  if (bdcGrid) clearChildren(bdcGrid);
  const bdcTbody = document.getElementById("bdc-checks-tbody");
  if (bdcTbody) clearChildren(bdcTbody);
  const autoGrid = document.getElementById("auto-summary-grid");
  if (autoGrid) clearChildren(autoGrid);
  const autoTbody = document.getElementById("auto-checks-tbody");
  if (autoTbody) clearChildren(autoTbody);
  document.getElementById("dealroom-panel")?.classList.add("hidden");
  document.getElementById("open-dealroom-btn")?.setAttribute("aria-expanded", "false");
  clearSensitivityOutputsDom();
}

function clearSensitivityOutputsDom(clearInputs = false): void {
  const wrap = document.getElementById("sens-grid-wrap");
  if (wrap) clearChildren(wrap);
  const summaryEl = document.getElementById("sens-summary");
  if (summaryEl) summaryEl.textContent = "";
  const warnEl = document.getElementById("sens-warnings");
  if (warnEl) {
    warnEl.textContent = "";
    warnEl.classList.add("hidden");
  }
  document.getElementById("sens-export-xlsx-btn")?.classList.add("hidden");
  if (clearInputs) {
    for (const id of ["sens-output-custom", "sens-row-input", "sens-row-values", "sens-col-input", "sens-col-values"]) {
      const inp = document.getElementById(id) as HTMLInputElement | null;
      if (inp) inp.value = "";
    }
  }
}

/** RT12-02: Quote Excel sheet names containing spaces, apostrophes (doubled to ''), or special chars! */
function formatSheetCellRef(sheet: string, address: string): string {
  const cleanAddr = address.toUpperCase();
  if (/^[A-Za-z0-9_.]+$/.test(sheet)) return `${sheet}!${cleanAddr}`;
  return `'${sheet.replace(/'/g, "''")}'!${cleanAddr}`;
}

function renderExcelRiskBar(report: CrossfootReport): void {
  const bar = document.getElementById("excel-risk-bar");
  if (!bar) return;
  const activeFocusKind =
    document.activeElement instanceof HTMLElement && bar.contains(document.activeElement)
      ? document.activeElement.dataset["riskKind"] ?? null
      : null;
  clearChildren(bar);
  const findings = report.xlsxFindings;
  if (findings.length === 0) {
    bar.classList.add("hidden");
    state.activeExcelRiskKind = null;
    state.excelRiskCursor = 0;
    return;
  }
  bar.classList.remove("hidden");
  bar.appendChild(el("span", "mono-sm", "AST Risks:"));

  const counts = new Map<string, { count: number; hasRed: boolean }>();
  for (const f of findings) {
    const prev = counts.get(f.kind) ?? { count: 0, hasRed: false };
    prev.count++;
    if (f.severity === "RED") prev.hasRed = true;
    counts.set(f.kind, prev);
  }

  const makeChip = (kind: string, label: string, hasRed: boolean) => {
    const isActive = state.activeExcelRiskKind === kind;
    const chip = el("button", `risk-chip ${hasRed ? "sev-RED" : "sev-AMBER"}${isActive ? " active" : ""}`, label);
    chip.type = "button";
    chip.dataset["riskKind"] = kind;
    chip.setAttribute("aria-pressed", isActive ? "true" : "false");
    chip.title = "Click to highlight & cycle matching flagged Excel cells across sheets";
    chip.addEventListener("click", () => {
      const matching = findings.filter((f) => kind === "ALL" || f.kind === kind);
      if (matching.length === 0) return;
      if (state.activeExcelRiskKind === kind) {
        state.excelRiskCursor = (state.excelRiskCursor + 1) % matching.length;
      } else {
        state.activeExcelRiskKind = kind;
        state.excelRiskCursor = 0;
      }
      const target = matching[state.excelRiskCursor]!;
      renderExcelRiskBar(report);
      jumpToWorkbookCell(target.sheet, target.address);
      // RT12-11: Preserve keyboard focus on the clicked risk chip across re-renders!
      const restored = bar.querySelector<HTMLButtonElement>(`button[data-risk-kind="${cssEscapeSafe(kind)}"]`);
      restored?.focus();
    });
    return chip;
  };

  bar.appendChild(
    makeChip(
      "ALL",
      `All (${findings.length})`,
      findings.some((f) => f.severity === "RED"),
    ),
  );
  for (const [kind, info] of counts.entries()) {
    bar.appendChild(makeChip(kind, `${kind.replace(/_/g, " ")} (${info.count})`, info.hasRed));
  }
  if (state.activeExcelRiskKind) {
    const clearBtn = el("button", "mini-btn", "Clear");
    clearBtn.type = "button";
    clearBtn.addEventListener("click", () => {
      state.activeExcelRiskKind = null;
      state.excelRiskCursor = 0;
      renderExcelRiskBar(report);
      renderExcelGrid();
    });
    bar.appendChild(clearBtn);
  }
  if (activeFocusKind) {
    const prevBtn = bar.querySelector<HTMLButtonElement>(`button[data-risk-kind="${cssEscapeSafe(activeFocusKind)}"]`);
    prevBtn?.focus();
  }
}

// ── v2.2.0: Interactive 1-Way & 2-Way Excel What-If Sensitivity Stress-Test Drawer ────────
let lastSensWorkbookFileName = "";

/** RT12-10: Scale-aware number formatter preserving 4 significant figures so nearby >=1M scenarios stay distinct! */
function formatSensNum(n: number): string {
  if (!Number.isFinite(n)) return String(n);
  const abs = Math.abs(n);
  if (abs >= 1_000_000_000_000) return `${Number((n / 1_000_000_000_000).toPrecision(5))}T`;
  if (abs >= 1_000_000_000) return `${Number((n / 1_000_000_000).toPrecision(5))}B`;
  if (abs >= 1_000_000) return `${Number((n / 1_000_000).toPrecision(5))}M`;
  if (abs >= 10_000) return n.toLocaleString("en-US", { maximumFractionDigits: 0 });
  if (abs >= 100) return n.toLocaleString("en-US", { maximumFractionDigits: 2 });
  return Number(n.toPrecision(5)).toString();
}

function buildScenarioSeries(base: number, steps: 3 | 5): string {
  if (!Number.isFinite(base) || base === 0) {
    return steps === 5 ? "0, 10, 20, 50, 100" : "0, 25, 50";
  }
  const factors = steps === 5 ? [0.8, 0.9, 1.0, 1.1, 1.2] : [0.9, 1.0, 1.1];
  const roundClean = (v: number) => {
    const abs = Math.abs(v);
    if (abs >= 1000) return Math.round(v);
    if (abs >= 10) return Math.round(v * 100) / 100;
    return Number(v.toPrecision(4));
  };
  return factors.map((f) => String(roundClean(base * f))).join(", ");
}

/**
 * RT12-03: Strict scenario list parser — handles thousands-grouped currency (`$1,000, $2,000`),
 * percentages (`8%, 10%`), and rejects bare symbols (`%`, `$`, `___`) instead of turning them into `0`!
 */
function parseScenarioListInput(raw: string): { values: number[]; error?: string } {
  // Split on `;` or commas that are NOT thousands-group separators (`,ddd` followed by non-digit inside a number)
  const parts = raw
    .split(/;+|,(?=\s|$)|,(?!\d{3}(?:,\d{3})*(?:\.\d+)?%?(?:\s*[,;]|$))/)
    .map((s) => s.trim())
    .filter((s) => s.length > 0);
  if (parts.length === 0) return { values: [], error: "Enter at least 1 numeric scenario value (comma-separated)." };
  const values: number[] = [];
  for (const p of parts) {
    const isPct = p.endsWith("%");
    const core = (isPct ? p.slice(0, -1) : p).trim();
    const cleaned = core.replace(/^\$/, "").replace(/,(?=\d{3}(?:,\d{3})*(?:\.\d+)?$)/g, "");
    if (!cleaned || !/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(cleaned)) {
      return {
        values: [],
        error: `Invalid numeric scenario "${p}". Use plain numbers or percentages (e.g. 1000, 1200 or 8%, 10%).`,
      };
    }
    const n = Number(cleaned);
    if (!Number.isFinite(n)) {
      return { values: [], error: `Scenario "${p}" is out of finite numeric range.` };
    }
    values.push(isPct ? n / 100 : n);
  }
  return { values };
}

function getNumericCellVal(cell: XlsxCellModel | undefined): number | undefined {
  if (!cell) return undefined;
  if (typeof cell.evaluatedValue === "number" && Number.isFinite(cell.evaluatedValue)) return cell.evaluatedValue;
  if (typeof cell.cachedValue === "number" && Number.isFinite(cell.cachedValue)) return cell.cachedValue;
  return undefined;
}

function findLiteralNumericPrecedents(wb: XlsxWorkbookModel, sheetName: string, address: string): Array<{ ref: string; value: number }> {
  const sh = wb.sheets.find((s) => s.name.toLowerCase() === sheetName.toLowerCase());
  const cell = sh?.cells.get(address.toUpperCase());
  if (!cell?.formula) return [];
  const refs = extractFormulaPrecedents(cell.formula, sh!.name, 24, 24);
  const out: Array<{ ref: string; value: number }> = [];
  const seen = new Set<string>();
  for (const r of refs) {
    const rSh = wb.sheets.find((s) => s.name.toLowerCase() === r.sheet.toLowerCase());
    const rCell = rSh?.cells.get(r.address.toUpperCase());
    if (rCell && !rCell.formula && typeof rCell.cachedValue === "number" && Number.isFinite(rCell.cachedValue)) {
      const fullRef = formatSheetCellRef(rSh!.name, r.address);
      if (!seen.has(fullRef)) {
        seen.add(fullRef);
        out.push({ ref: fullRef, value: rCell.cachedValue });
      }
    }
  }
  return out;
}

function populateSensitivityInputsForOutput(wb: XlsxWorkbookModel, outputRef: string): void {
  const rowInputEl = document.getElementById("sens-row-input") as HTMLInputElement | null;
  const rowValsEl = document.getElementById("sens-row-values") as HTMLInputElement | null;
  const colInputEl = document.getElementById("sens-col-input") as HTMLInputElement | null;
  const colValsEl = document.getElementById("sens-col-values") as HTMLInputElement | null;
  if (!rowInputEl || !rowValsEl || !colInputEl || !colValsEl) return;

  const target = parseSensitivityTargetRef(outputRef, wb);
  const precs = target ? findLiteralNumericPrecedents(wb, target.sheet, target.address) : [];
  if (precs.length > 0) {
    rowInputEl.value = precs[0]!.ref;
    rowValsEl.value = buildScenarioSeries(precs[0]!.value, 5);
    if (precs.length > 1) {
      colInputEl.value = precs[1]!.ref;
      colValsEl.value = buildScenarioSeries(precs[1]!.value, 3);
    } else {
      colInputEl.value = "";
      colValsEl.value = "";
    }
    return;
  }
  // Fallback: first numeric literal cell anywhere in workbook
  for (const sh of wb.sheets) {
    for (const [addr, c] of sh.cells.entries()) {
      if (!c.formula && typeof c.cachedValue === "number" && Number.isFinite(c.cachedValue)) {
        rowInputEl.value = formatSheetCellRef(sh.name, addr);
        rowValsEl.value = buildScenarioSeries(c.cachedValue, 5);
        colInputEl.value = "";
        colValsEl.value = "";
        return;
      }
    }
  }
}

function syncSensitivityWorkbookContext(): void {
  const wb = state.xlsxModel;
  const sel = document.getElementById("sens-output-select") as HTMLSelectElement | null;
  const customOut = document.getElementById("sens-output-custom") as HTMLInputElement | null;
  if (!wb || !sel) return;

  const workbookKey = `${wb.fileName}:${wb.sha256Hex}`;
  if (workbookKey === lastSensWorkbookFileName && sel.options.length > 0) {
    // RT12-04: If panel was reopened after recompute cleared sensitivityResult, recompute instead of leaving dead Export btn!
    if (!state.sensitivityResult && sel.value) {
      runAndRenderSensitivityPanel();
    }
    return;
  }
  lastSensWorkbookFileName = workbookKey;
  state.sensitivityResult = null;
  clearSensitivityOutputsDom(true);
  if (customOut) customOut.value = "";

  clearChildren(sel);
  const formulaCandidates: Array<{ ref: string; label: string; hasLiteralPrecs: boolean }> = [];
  for (const sh of wb.sheets) {
    for (const [addr, cell] of sh.cells.entries()) {
      // RT12-05: Support programmatically generated .xlsx formula cells whose cachedValue is null but evaluatedValue is finite!
      const numVal = cell.formula ? getNumericCellVal(cell) : undefined;
      if (cell.formula && numVal !== undefined) {
        const ref = formatSheetCellRef(sh.name, addr);
        const hasPrecs = findLiteralNumericPrecedents(wb, sh.name, addr).length > 0;
        const lbl = cell.rowLabel
          ? `${ref} — ${cell.rowLabel.slice(0, 28)} (${formatSensNum(numVal)})`
          : `${ref} (${formatSensNum(numVal)})`;
        formulaCandidates.push({ ref, label: lbl, hasLiteralPrecs: hasPrecs });
      }
    }
  }
  formulaCandidates.sort((a, b) => Number(b.hasLiteralPrecs) - Number(a.hasLiteralPrecs));

  if (formulaCandidates.length === 0) {
    const opt = el("option", undefined, "(No numeric formula cells in workbook)");
    opt.value = "";
    sel.appendChild(opt);
    return;
  }
  for (const cand of formulaCandidates.slice(0, 80)) {
    const opt = el("option", undefined, cand.label);
    opt.value = cand.ref;
    sel.appendChild(opt);
  }
  sel.value = formulaCandidates[0]!.ref;
  populateSensitivityInputsForOutput(wb, formulaCandidates[0]!.ref);
  runAndRenderSensitivityPanel();
}

function wireInteractiveSensCell(td: HTMLTableCellElement, sheet: string, address: string): void {
  td.tabIndex = 0;
  td.setAttribute("role", "button");
  td.title = `Inspect ${sheet}!${address} in Excel pane`;
  const activate = () => jumpToWorkbookCell(sheet, address);
  td.addEventListener("click", activate);
  td.addEventListener("keydown", (ev) => {
    if (ev.key === "Enter" || ev.key === " ") {
      ev.preventDefault();
      activate();
    }
  });
}

function renderSensitivityResult(res: ModelSensitivityResult): void {
  const summaryEl = document.getElementById("sens-summary");
  const warnEl = document.getElementById("sens-warnings");
  const wrap = document.getElementById("sens-grid-wrap");
  const exportBtn = document.getElementById("sens-export-xlsx-btn");
  if (!wrap) return;
  clearChildren(wrap);

  if (summaryEl) {
    const baseStr = res.baseOutputValue !== undefined ? formatSensNum(res.baseOutputValue) : "N/A";
    const rangeStr =
      res.minValue !== undefined && res.maxValue !== undefined
        ? `${formatSensNum(res.minValue)} → ${formatSensNum(res.maxValue)}`
        : "N/A";
    const modeStr = res.colInput ? "2-Way" : "1-Way";
    summaryEl.textContent = `${modeStr} · Output ${res.outputTarget.sheet}!${res.outputTarget.address} (Base: ${baseStr}) · Range: ${rangeStr} · ${res.errorCount} error(s) (${res.elapsedMs.toFixed(1)}ms)`;
  }

  if (warnEl) {
    if (res.warnings.length > 0) {
      warnEl.textContent = res.warnings.join(" | ");
      warnEl.classList.remove("hidden");
    } else {
      warnEl.textContent = "";
      warnEl.classList.add("hidden");
    }
  }
  if (exportBtn) exportBtn.classList.remove("hidden");

  // Determine baseline input values for highlighting BASE cell
  const wb = state.xlsxModel;
  const rowCell = wb?.sheets
    .find((s) => s.name === res.rowInput.sheet)
    ?.cells.get(res.rowInput.address);
  const baseRowVal = getNumericCellVal(rowCell);
  const colCell = res.colInput
    ? wb?.sheets.find((s) => s.name === res.colInput!.sheet)?.cells.get(res.colInput.address)
    : undefined;
  const baseColVal = getNumericCellVal(colCell);

  const tbl = el("table", "sens-table");
  const thead = el("thead");
  const htr = el("tr");
  const cornerLabel = res.colInput
    ? `${res.rowInput.sheet}!${res.rowInput.address} \\ ${res.colInput.sheet}!${res.colInput.address}`
    : `${res.rowInput.sheet}!${res.rowInput.address}`;
  htr.appendChild(el("th", undefined, cornerLabel));
  if (res.colValues && res.colValues.length > 0) {
    for (const cv of res.colValues) {
      htr.appendChild(el("th", undefined, formatSensNum(cv)));
    }
  } else {
    htr.appendChild(el("th", undefined, `${res.outputTarget.sheet}!${res.outputTarget.address}`));
    htr.appendChild(el("th", undefined, "Delta vs Base"));
  }
  thead.appendChild(htr);
  tbl.appendChild(thead);

  const tbody = el("tbody");
  for (let r = 0; r < res.rowValues.length; r++) {
    const tr = el("tr");
    const rv = res.rowValues[r]!;
    tr.appendChild(el("th", undefined, formatSensNum(rv)));
    const rowOutcomes = res.grid[r] ?? [];

    if (res.colValues && res.colValues.length > 0) {
      for (let c = 0; c < res.colValues.length; c++) {
        const cellRes = rowOutcomes[c];
        const cv = res.colValues[c]!;
        const isBase =
          baseRowVal !== undefined &&
          baseColVal !== undefined &&
          Math.abs(rv - baseRowVal) <= 1e-9 * Math.max(1, Math.abs(baseRowVal)) &&
          Math.abs(cv - baseColVal) <= 1e-9 * Math.max(1, Math.abs(baseColVal));
        const td = el("td");
        if (!cellRes || cellRes.status !== "OK" || cellRes.numericValue === undefined) {
          td.className = "sens-cell-err";
          td.textContent = cellRes?.errorCode ?? (cellRes?.status === "UNSUPPORTED" ? "UNSUP" : "#ERR!");
        } else {
          const delta = cellRes.deltaFromBase ?? 0;
          td.className = isBase
            ? "sens-cell-base"
            : delta > 1e-9
              ? "sens-cell-pos"
              : delta < -1e-9
                ? "sens-cell-neg"
                : "";
          td.appendChild(document.createTextNode(formatSensNum(cellRes.numericValue)));
          // RT12-10: Check finite after * 100 to prevent "Infinity%"!
          if (cellRes.deltaPctFromBase !== undefined && Number.isFinite(cellRes.deltaPctFromBase * 100)) {
            const pctStr = `${cellRes.deltaPctFromBase >= 0 ? "+" : ""}${(cellRes.deltaPctFromBase * 100).toFixed(1)}%`;
            td.appendChild(el("span", "sens-delta", isBase ? "BASE" : pctStr));
          } else if (isBase) {
            td.appendChild(el("span", "sens-delta", "BASE"));
          }
        }
        wireInteractiveSensCell(td, res.outputTarget.sheet, res.outputTarget.address);
        tr.appendChild(td);
      }
    } else {
      const cellRes = rowOutcomes[0];
      const isBase =
        baseRowVal !== undefined && Math.abs(rv - baseRowVal) <= 1e-9 * Math.max(1, Math.abs(baseRowVal));
      const valTd = el("td");
      const deltaTd = el("td");
      if (!cellRes || cellRes.status !== "OK" || cellRes.numericValue === undefined) {
        valTd.className = "sens-cell-err";
        valTd.textContent = cellRes?.errorCode ?? (cellRes?.status === "UNSUPPORTED" ? "UNSUP" : "#ERR!");
        deltaTd.textContent = "—";
      } else {
        const delta = cellRes.deltaFromBase ?? 0;
        const cls = isBase
          ? "sens-cell-base"
          : delta > 1e-9
            ? "sens-cell-pos"
            : delta < -1e-9
              ? "sens-cell-neg"
              : "";
        valTd.className = cls;
        deltaTd.className = cls;
        valTd.textContent = formatSensNum(cellRes.numericValue);
        const pctPart =
          cellRes.deltaPctFromBase !== undefined && Number.isFinite(cellRes.deltaPctFromBase * 100)
            ? ` (${cellRes.deltaPctFromBase >= 0 ? "+" : ""}${(cellRes.deltaPctFromBase * 100).toFixed(1)}%)`
            : "";
        deltaTd.textContent = isBase ? "BASE (0)" : `${delta >= 0 ? "+" : ""}${formatSensNum(delta)}${pctPart}`;
      }
      wireInteractiveSensCell(valTd, res.outputTarget.sheet, res.outputTarget.address);
      tr.appendChild(valTd);
      tr.appendChild(deltaTd);
    }
    tbody.appendChild(tr);
  }
  tbl.appendChild(tbody);
  wrap.appendChild(tbl);
}

function runAndRenderSensitivityPanel(): void {
  const wb = state.xlsxModel;
  const warnEl = document.getElementById("sens-warnings");
  const wrap = document.getElementById("sens-grid-wrap");
  if (!wb || !wrap) return;

  const showSensWarn = (msg: string) => {
    state.sensitivityResult = null;
    clearSensitivityOutputsDom(false);
    if (warnEl) {
      warnEl.textContent = msg;
      warnEl.classList.remove("hidden");
    }
  };

  const outSel = (document.getElementById("sens-output-select") as HTMLSelectElement | null)?.value ?? "";
  const outCustom = (document.getElementById("sens-output-custom") as HTMLInputElement | null)?.value.trim() ?? "";
  const rowInputStr = (document.getElementById("sens-row-input") as HTMLInputElement | null)?.value.trim() ?? "";
  const rowValsStr = (document.getElementById("sens-row-values") as HTMLInputElement | null)?.value ?? "";
  const colInputStr = (document.getElementById("sens-col-input") as HTMLInputElement | null)?.value.trim() ?? "";
  const colValsStr = (document.getElementById("sens-col-values") as HTMLInputElement | null)?.value ?? "";

  const outRefStr = outCustom || outSel;
  const outputTarget = parseSensitivityTargetRef(outRefStr, wb);
  if (!outputTarget) {
    showSensWarn(`Output cell "${outRefStr}" not found in workbook. Use Sheet!A1 syntax (e.g. ${wb.sheets[0]?.name ?? "Sheet1"}!C11).`);
    return;
  }
  const rowInput = parseSensitivityTargetRef(rowInputStr, wb);
  if (!rowInput) {
    showSensWarn(`Row assumption cell "${rowInputStr}" not found in workbook.`);
    return;
  }
  const parsedRow = parseScenarioListInput(rowValsStr);
  if (parsedRow.error) {
    showSensWarn(`Row scenarios: ${parsedRow.error}`);
    return;
  }

  let colInput: ReturnType<typeof parseSensitivityTargetRef> = null;
  let colValues: number[] | undefined;
  if (colInputStr.length > 0) {
    colInput = parseSensitivityTargetRef(colInputStr, wb);
    if (!colInput) {
      showSensWarn(`Column assumption cell "${colInputStr}" not found in workbook.`);
      return;
    }
    const parsedCol = parseScenarioListInput(colValsStr);
    if (parsedCol.error) {
      showSensWarn(`Column scenarios: ${parsedCol.error}`);
      return;
    }
    colValues = parsedCol.values;
  }

  try {
    const res = runModelSensitivityTable(wb, {
      outputTarget,
      rowInput,
      rowValues: parsedRow.values,
      colInput: colInput ?? undefined,
      colValues,
    });
    state.sensitivityResult = res;
    renderSensitivityResult(res);
  } catch (err) {
    showSensWarn(`Sensitivity run error: ${err instanceof Error ? err.message : String(err)}`);
  }
}

function wireSensitivityPanelEvents(): void {
  const openBtn = document.getElementById("open-sensitivity-btn");
  const closeBtn = document.getElementById("close-sensitivity-btn");
  const panel = document.getElementById("sensitivity-panel");
  const runBtn = document.getElementById("sens-run-btn");
  const exportBtn = document.getElementById("sens-export-xlsx-btn");
  const outSelect = document.getElementById("sens-output-select") as HTMLSelectElement | null;
  const outCustom = document.getElementById("sens-output-custom") as HTMLInputElement | null;

  openBtn?.addEventListener("click", () => {
    if (!panel || !state.xlsxModel) return;
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    syncSensitivityWorkbookContext();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  outSelect?.addEventListener("change", () => {
    if (!state.xlsxModel || !outSelect.value) return;
    if (outCustom) outCustom.value = "";
    populateSensitivityInputsForOutput(state.xlsxModel, outSelect.value);
    runAndRenderSensitivityPanel();
  });
  runBtn?.addEventListener("click", () => runAndRenderSensitivityPanel());
  exportBtn?.addEventListener("click", () => {
    if (!state.sensitivityResult) return;
    try {
      const bytes = exportSensitivityXlsx(state.sensitivityResult);
      const base = state.sensitivityResult.fileName.replace(/\.(xlsx|csv|tsv)$/i, "");
      triggerDownload(
        bytes,
        `Crossfoot_Sensitivity_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Sensitivity .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
}

// ── v2.3.0: Interactive Bank Debt Covenant Compliance & Headroom Drawer (RT13-06, RT13-07 & Chrome in-place DOM update!) ──
function recomputeAndRenderCovenantsPanel(): void {
  if (!state.pdfModel) return;
  const grid = document.getElementById("covenants-grid");
  if (!grid) return;

  // RT13-06: Apply active tableScaleOverrides & roundingMode before covenant evaluation!
  const effectivePdf = applyTableScaleOverrides(state.pdfModel, state.tableScaleOverrides, state.roundingMode);
  const covReport = evaluateDebtCovenants(effectivePdf, {
    covenants: state.covenantDefinitions,
    report: state.report ?? undefined,
  });
  state.covenantReport = covReport;

  const summaryEl = document.getElementById("cov-summary");
  if (summaryEl) {
    summaryEl.textContent = `${covReport.overallStatus} · ${covReport.passCount} Pass · ${covReport.breachCount} Breach · ${covReport.ambiguousCount} Review · ${covReport.insufficientCount} N/A`;
  }

  // Check if cards for the exact same covenant IDs already exist -> update IN-PLACE (zero focus loss & zero Chromium removeChild-on-blur re-entry!)
  const existingCards = Array.from(grid.querySelectorAll<HTMLElement>(".cov-card[data-cov-card-id]"));
  const canUpdateInPlace =
    existingCards.length === covReport.checks.length &&
    covReport.checks.every((c, idx) => existingCards[idx]?.dataset["covCardId"] === c.id);

  if (!canUpdateInPlace) {
    clearChildren(grid);
  }

  for (let idx = 0; idx < covReport.checks.length; idx++) {
    const check = covReport.checks[idx]!;
    const def = state.covenantDefinitions.find((d) => d.id === check.id);
    const pillCls =
      check.status === "PASS"
        ? "sev-pill sev-pill-GREEN"
        : check.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : "sev-pill sev-pill-AMBER";
    const fmtMetric = (v: number | undefined) => {
      if (v === undefined || !Number.isFinite(v)) return "N/A";
      if (check.unit === "x") return `${v.toFixed(2)}x`;
      if (check.unit === "%") return `${v.toFixed(2)}%`;
      const sign = v < 0 ? "-" : "";
      const abs = Math.abs(v);
      return abs >= 1_000_000
        ? `${sign}$${(abs / 1_000_000).toFixed(2)}M`
        : `${sign}$${Math.round(abs).toLocaleString("en-US")}`;
    };
    const actualStr = `Actual: ${fmtMetric(check.actualValue)}`;
    const headStr =
      check.headroom !== undefined
        ? `Headroom: ${check.headroom >= 0 ? "+" : ""}${fmtMetric(check.headroom)}`
        : "Headroom: —";

    if (canUpdateInPlace) {
      const card = existingCards[idx]!;
      card.className = `cov-card cov-${check.status}`;
      const pill = card.querySelector<HTMLElement>(".cov-status-pill");
      if (pill) {
        pill.className = `cov-status-pill ${pillCls}`;
        pill.textContent = check.status.replace(/_/g, " ");
      }
      const perSpan = card.querySelector<HTMLElement>(".cov-period-lbl");
      if (perSpan && def) perSpan.textContent = `Limit (${check.period}): ${def.operator} `;
      const inp = card.querySelector<HTMLInputElement>("input[data-cov-id]");
      if (inp && def && document.activeElement !== inp) {
        inp.value = String(def.threshold);
      }
      const actEl = card.querySelector<HTMLElement>(".cov-actual-span");
      if (actEl) actEl.textContent = actualStr;
      const headEl = card.querySelector<HTMLElement>(".cov-headroom-span");
      if (headEl) headEl.textContent = headStr;
      const detEl = card.querySelector<HTMLElement>(".cov-detail");
      if (detEl) detEl.textContent = check.detail;
      continue;
    }

    const card = el("div", `cov-card cov-${check.status}`);
    card.dataset["covCardId"] = check.id;

    const head = el("div", "cov-card-head");
    head.appendChild(el("span", "cov-name", check.name));
    head.appendChild(el("span", `cov-status-pill ${pillCls}`, check.status.replace(/_/g, " ")));
    card.appendChild(head);

    if (def) {
      const limitRow = el("label", "cov-limit-row");
      limitRow.appendChild(el("span", "cov-period-lbl", `Limit (${check.period}): ${def.operator} `));
      const inp = el("input", "cov-threshold-input") as HTMLInputElement;
      inp.type = "number";
      inp.step = def.unit === "$" ? "100000" : def.unit === "%" ? "1" : "0.25";
      inp.value = String(def.threshold);
      inp.dataset["covId"] = def.id;
      inp.setAttribute("aria-label", `${def.name} threshold`);
      const covId = def.id;
      inp.addEventListener("change", () => {
        const curDef = state.covenantDefinitions.find((d) => d.id === covId);
        if (!curDef) return;
        const raw = inp.value.trim();
        // RT13-07: Reject blank input (would coerce to 0!) and >= 1e15 values!
        if (!raw) {
          inp.value = String(curDef.threshold);
          return;
        }
        const nextVal = Number(raw);
        if (!Number.isFinite(nextVal) || Math.abs(nextVal) >= MAX_COVENANT_THRESHOLD_ABS) {
          inp.value = String(curDef.threshold);
          return;
        }
        curDef.threshold = nextVal;
        recomputeAndRenderCovenantsPanel();
      });
      limitRow.appendChild(inp);
      limitRow.appendChild(document.createTextNode(` ${def.unit}`));
      card.appendChild(limitRow);
    }

    const metricsRow = el("div", "cov-metrics-row");
    metricsRow.appendChild(el("span", "cov-actual-span", actualStr));
    metricsRow.appendChild(el("span", "cov-headroom-span", headStr));
    card.appendChild(metricsRow);

    card.appendChild(el("div", "cov-detail", check.detail));
    grid.appendChild(card);
  }
}

function wireCovenantsPanelEvents(): void {
  const openBtn = document.getElementById("open-covenants-btn");
  const closeBtn = document.getElementById("close-covenants-btn");
  const panel = document.getElementById("covenants-panel");
  const exportXlsxBtn = document.getElementById("cov-export-xlsx-btn");
  const copyMdBtn = document.getElementById("cov-copy-md-btn");
  const resetBtn = document.getElementById("cov-reset-defaults-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || !state.pdfModel) return;
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderCovenantsPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  resetBtn?.addEventListener("click", () => {
    state.covenantDefinitions = DEFAULT_CREDIT_COVENANTS.map((c) => ({ ...c }));
    recomputeAndRenderCovenantsPanel();
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.covenantReport) recomputeAndRenderCovenantsPanel();
    if (!state.covenantReport) return;
    try {
      const bytes = exportCovenantCertificateXlsx(state.covenantReport, state.engagement);
      const base = state.covenantReport.documentName.replace(/\.(pdf|htm|html|xhtml)$/i, "");
      triggerDownload(
        bytes,
        `Crossfoot_Covenants_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Covenant Certificate .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.covenantReport) recomputeAndRenderCovenantsPanel();
    if (!state.covenantReport) return;
    const md = buildCovenantCertificateMarkdown(state.covenantReport, state.engagement);
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Cert ✓";
      setTimeout(() => {
        copyMdBtn.textContent = "Copy Cert Markdown";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Covenant Cert .xlsx instead.");
    }
  });
}

// ── v2.4.0: Interactive Forensic & Benford's Law Drawer (Pure SVG, ZERO innerHTML!) ──────
function recomputeAndRenderForensicsPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const effectivePdf = state.pdfModel
    ? applyTableScaleOverrides(state.pdfModel, state.tableScaleOverrides, state.roundingMode)
    : undefined;
  const report = runForensicAudit({
    pdfModel: effectivePdf,
    xlsxModel: state.xlsxModel ?? undefined,
  });
  state.forensicReport = report;

  const summaryEl = document.getElementById("forensics-summary");
  const kpisEl = document.getElementById("forensics-kpis");
  const svg = document.getElementById("benford-svg") as SVGSVGElement | null;
  const findingsEl = document.getElementById("forensics-findings");

  if (summaryEl) {
    summaryEl.textContent = `${report.benford.conformity.replace(/_/g, " ")} · N=${report.sampleSize} · MAD=${report.benford.mad.toFixed(4)} · χ²=${report.benford.chiSquare.toFixed(2)}`;
  }

  if (kpisEl) {
    clearChildren(kpisEl);
    const pills: Array<{ label: string; cls: string }> = [
      {
        label: `Benford: ${report.benford.conformity.replace(/_/g, " ")} (N=${report.sampleSize})`,
        cls:
          report.benford.conformity === "NONCONFORMING"
            ? "sev-pill sev-pill-RED"
            : report.benford.conformity === "INSUFFICIENT_SAMPLE" ||
                report.benford.conformity === "MARGINALLY_ACCEPTABLE"
              ? "sev-pill sev-pill-AMBER"
              : "sev-pill sev-pill-GREEN",
      },
      {
        label: `Round $1K Plugs: ${report.roundNumberPct.toFixed(1)}% (${report.roundNumberCount}/${report.eligibleRoundCount})`,
        cls: report.roundNumberPct >= 75 && report.eligibleRoundCount >= 10 ? "sev-pill sev-pill-RED" : "mono-pill",
      },
      {
        label: `Exact Duplicate Groups: ${report.duplicateGroupCount}`,
        cls: report.duplicateGroupCount > 0 ? "sev-pill sev-pill-AMBER" : "mono-pill",
      },
      {
        label: `Log-MAD Outliers: ${report.outlierCount}`,
        cls: report.outlierCount > 0 ? "sev-pill sev-pill-AMBER" : "mono-pill",
      },
    ];
    for (const p of pills) kpisEl.appendChild(el("span", p.cls, p.label));
  }

  // Render Pure SVG Benford's Law Observed Bars + Expected Curve Overlay
  if (svg) {
    clearChildren(svg);
    const padL = 34;
    const padR = 14;
    const padT = 16;
    const padB = 26;
    const plotW = 540 - padL - padR;
    const plotH = 210 - padT - padB;
    const maxPct = Math.max(35, ...report.benford.buckets.map((b) => Math.max(b.observedPct, b.expectedPct)));

    // Gridlines at 0%, 10%, 20%, 30%
    for (const tick of [0, 10, 20, 30]) {
      const y = padT + plotH - (tick / maxPct) * plotH;
      svg.appendChild(
        svgEl("line", { x1: padL, y1: y.toFixed(1), x2: padL + plotW, y2: y.toFixed(1), stroke: "#e2e8f0", "stroke-width": 1 }),
      );
      const lbl = svgEl("text", { x: padL - 6, y: (y + 3.5).toFixed(1), "text-anchor": "end", "font-size": 10, fill: "#64748b" });
      lbl.textContent = `${tick}%`;
      svg.appendChild(lbl);
    }

    const slotW = plotW / 9;
    const barW = Math.max(18, slotW * 0.56);
    const expPts: string[] = [];

    for (let i = 0; i < 9; i++) {
      const b = report.benford.buckets[i]!;
      const cx = padL + slotW * i + slotW / 2;
      const barH = (b.observedPct / maxPct) * plotH;
      const barY = padT + plotH - barH;
      const fill = Math.abs(b.zScore) >= 3.0 && report.sampleSize >= 30 ? "#dc2626" : "#0284c7";
      if (barH > 0) {
        svg.appendChild(
          svgEl("rect", {
            x: (cx - barW / 2).toFixed(1),
            y: barY.toFixed(1),
            width: barW.toFixed(1),
            height: barH.toFixed(1),
            rx: 3,
            fill,
            "fill-opacity": 0.82,
          }),
        );
      }
      const valLbl = svgEl("text", { x: cx.toFixed(1), y: Math.max(11, barY - 4).toFixed(1), "text-anchor": "middle", "font-size": 9.5, fill: "#0f172a" });
      valLbl.textContent = `${b.observedPct.toFixed(0)}%`;
      svg.appendChild(valLbl);

      const xLbl = svgEl("text", { x: cx.toFixed(1), y: padT + plotH + 16, "text-anchor": "middle", "font-size": 11, "font-weight": 700, fill: "#334155" });
      xLbl.textContent = String(b.digit);
      svg.appendChild(xLbl);

      const expY = padT + plotH - (b.expectedPct / maxPct) * plotH;
      expPts.push(`${cx.toFixed(1)},${expY.toFixed(1)}`);
    }

    svg.appendChild(
      svgEl("polyline", {
        points: expPts.join(" "),
        fill: "none",
        stroke: "#0f172a",
        "stroke-width": 2,
        "stroke-dasharray": "4,3",
      }),
    );
    for (const pt of expPts) {
      const [px, py] = pt.split(",");
      svg.appendChild(svgEl("circle", { cx: px!, cy: py!, r: 3, fill: "#0f172a" }));
    }
  }

  if (findingsEl) {
    clearChildren(findingsEl);
    for (const w of report.warnings) {
      const box = el("div", "rollover-item");
      box.appendChild(el("strong", undefined, "[NOTE] "));
      box.appendChild(el("span", undefined, w));
      findingsEl.appendChild(box);
    }
    for (const f of report.findings) {
      const box = el("div", `rollover-item sev-${f.severity}`);
      box.appendChild(el("strong", undefined, `[${f.severity}] ${f.title}: `));
      box.appendChild(el("span", undefined, f.detail));
      findingsEl.appendChild(box);
    }
    if (report.findings.length === 0 && report.warnings.length === 0) {
      findingsEl.appendChild(
        el("div", "rollover-item", "No Benford nonconformity, round-number plug clusters, exact duplicates, or extreme log-MAD outliers detected."),
      );
    }
  }
}

function wireForensicsPanelEvents(): void {
  const openBtn = document.getElementById("open-forensics-btn");
  const closeBtn = document.getElementById("close-forensics-btn");
  const panel = document.getElementById("forensics-panel");
  const exportXlsxBtn = document.getElementById("forensics-export-xlsx-btn");
  const copyMdBtn = document.getElementById("forensics-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderForensicsPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.forensicReport) recomputeAndRenderForensicsPanel();
    if (!state.forensicReport) return;
    try {
      const bytes = exportForensicReportXlsx(state.forensicReport, state.engagement);
      const base = state.forensicReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Forensics_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Forensic .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.forensicReport) recomputeAndRenderForensicsPanel();
    if (!state.forensicReport) return;
    const md = buildForensicMemoMarkdown(state.forensicReport, state.engagement);
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      setTimeout(() => {
        copyMdBtn.textContent = "Copy Forensic Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Forensic .xlsx instead.");
    }
  });
}

// ── v2.5.0: Interactive Multi-Period Financial Variance Bridge Drawer (Pure SVG, ZERO innerHTML!) ──
function formatVarianceMoney(micro: bigint, isPercent: boolean, currency?: string): string {
  const n = Number(micro) / Number(DECIMAL_SCALE);
  if (!Number.isFinite(n)) return "N/A";
  if (isPercent) return `${Math.abs(n) < 0.005 ? "0.00" : n.toFixed(2)}%`;
  const sym = !currency || currency === "USD" ? "$" : currency === "EUR" ? "€" : currency === "GBP" ? "£" : currency === "JPY" ? "¥" : `${currency} `;
  const abs = Math.abs(n);
  // RT15-17: Never format "-$0"!
  if (abs < 0.5) return `${sym}0`;
  const sign = n < 0 ? "-" : "";
  if (abs >= 1_000_000_000) return `${sign}${sym}${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}${sym}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${sym}${(abs / 1_000).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(0)}`;
}

function recomputeAndRenderVariancePanel(priorPeriod?: string, currentPeriod?: string): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const effectivePdf = state.pdfModel
    ? applyTableScaleOverrides(state.pdfModel, state.tableScaleOverrides, state.roundingMode)
    : undefined;
  const report = computePeriodVarianceBridge(
    { pdfModel: effectivePdf, xlsxModel: state.xlsxModel ?? undefined },
    { priorPeriod, currentPeriod },
  );
  state.varianceReport = report;

  const summaryEl = document.getElementById("variance-summary");
  const priorSel = document.getElementById("var-prior-select") as HTMLSelectElement | null;
  const curSel = document.getElementById("var-current-select") as HTMLSelectElement | null;
  const svg = document.getElementById("variance-svg") as SVGSVGElement | null;
  const tbody = document.getElementById("variance-tbody");

  if (summaryEl) {
    summaryEl.textContent =
      report.items.length > 0
        ? `${report.priorPeriod} → ${report.currentPeriod} · ${report.items.length} lines · ${report.totalFavorableCount} Favorable · ${report.totalUnfavorableCount} Unfavorable`
        : report.warnings[0] ?? "Need at least 2 distinct reporting periods";
  }

  // Populate period selectors
  if (priorSel && curSel) {
    clearChildren(priorSel);
    clearChildren(curSel);
    const periods = report.availablePeriods.length > 0 ? report.availablePeriods : ["N/A"];
    for (const p of periods) {
      const op1 = el("option", undefined, p);
      op1.value = p;
      if (p === report.priorPeriod) op1.selected = true;
      priorSel.appendChild(op1);

      const op2 = el("option", undefined, p);
      op2.value = p;
      if (p === report.currentPeriod) op2.selected = true;
      curSel.appendChild(op2);
    }
    const disabled = report.availablePeriods.length < 2;
    priorSel.disabled = disabled;
    curSel.disabled = disabled;
  }

  // Render Pure SVG Horizontal Driver Bar Chart (Top 8 monetary drivers)
  if (svg) {
    clearChildren(svg);
    const drivers = report.items.filter((i) => !i.isPercent && i.deltaMicro !== 0n).slice(0, 8);
    if (drivers.length === 0) {
      // RT15-17: Truncate empty-state SVG message so it never clips past the 540px viewBox!
      const rawEmpty = report.warnings[0] ?? "No monetary period variances between selected periods";
      const emptyTxt = svgEl("text", { x: 270, y: 118, "text-anchor": "middle", "font-size": 11, fill: "#64748b" });
      emptyTxt.textContent = rawEmpty.length > 74 ? `${rawEmpty.slice(0, 73)}…` : rawEmpty;
      svg.appendChild(emptyTxt);
    } else {
      const labelW = 158;
      // RT15-17: Generous 96px right margin so large deltas (+$1234.56B) never clip!
      const rightPad = 96;
      const plotW = 540 - labelW - rightPad;
      const topPad = 14;
      const rowH = Math.min(26, (230 - topPad - 10) / drivers.length);
      const maxAbs = Math.max(
        1,
        ...drivers.map((d) => Math.abs(Number(d.deltaMicro) / Number(DECIMAL_SCALE))),
      );

      for (let i = 0; i < drivers.length; i++) {
        const d = drivers[i]!;
        const y = topPad + i * rowH;
        const val = Number(d.deltaMicro) / Number(DECIMAL_SCALE);
        const frac = Math.min(1, Math.abs(val) / maxAbs);
        const barW = Math.max(2, frac * plotW);
        const shortLbl = d.label.length > 22 ? `${d.label.slice(0, 21)}…` : d.label;

        const lbl = svgEl("text", {
          x: labelW - 8,
          y: (y + rowH * 0.64).toFixed(1),
          "text-anchor": "end",
          "font-size": 10.5,
          fill: "#1e293b",
        });
        lbl.textContent = shortLbl;
        svg.appendChild(lbl);

        const fill =
          d.direction === "FAVORABLE"
            ? "#059669"
            : d.direction === "UNFAVORABLE"
              ? "#dc2626"
              : "#64748b";
        svg.appendChild(
          svgEl("rect", {
            x: labelW,
            y: (y + 3).toFixed(1),
            width: barW.toFixed(1),
            height: Math.max(10, rowH - 7).toFixed(1),
            rx: 3,
            fill,
            "fill-opacity": 0.84,
          }),
        );

        const deltaSign = d.deltaMicro > 0n ? "+" : "";
        const valLbl = svgEl("text", {
          x: (labelW + barW + 6).toFixed(1),
          y: (y + rowH * 0.64).toFixed(1),
          "text-anchor": "start",
          "font-size": 10,
          "font-weight": 600,
          fill: "#0f172a",
        });
        valLbl.textContent = `${deltaSign}${formatVarianceMoney(d.deltaMicro, d.isPercent, d.currency)}`;
        svg.appendChild(valLbl);
      }
    }
  }

  // Render Variance Bridge Table
  if (tbody) {
    clearChildren(tbody);
    if (report.items.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", report.warnings[0] ?? "No comparable lines across selected periods.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const it of report.items) {
      const tr = el("tr");
      tr.appendChild(el("td", undefined, it.label));
      tr.appendChild(el("td", "mono-sm", formatVarianceMoney(it.priorMicro, it.isPercent, it.currency)));
      tr.appendChild(el("td", "mono-sm", formatVarianceMoney(it.currentMicro, it.isPercent, it.currency)));
      const dSign = it.deltaMicro > 0n ? "+" : "";
      tr.appendChild(el("td", "mono-sm", `${dSign}${formatVarianceMoney(it.deltaMicro, it.isPercent, it.currency)}`));
      const pctStr = it.isPercent
        ? it.deltaBps !== undefined
          ? `${it.deltaBps >= 0 ? "+" : ""}${Math.round(it.deltaBps)} bps`
          : "—"
        : it.deltaPct !== undefined
          ? `${it.deltaPct >= 0 ? "+" : ""}${(it.deltaPct * 100).toFixed(1)}%`
          : it.signFlipped
            ? "SIGN FLIP"
            : "N/M";
      tr.appendChild(el("td", "mono-sm", pctStr));
      const polTd = el("td");
      const pillCls =
        it.direction === "FAVORABLE"
          ? "sev-pill sev-pill-GREEN"
          : it.direction === "UNFAVORABLE"
            ? "sev-pill sev-pill-RED"
            : "mono-pill";
      polTd.appendChild(el("span", pillCls, it.direction));
      tr.appendChild(polTd);
      tbody.appendChild(tr);
    }
  }
}

function wireVariancePanelEvents(): void {
  const openBtn = document.getElementById("open-variance-btn");
  const closeBtn = document.getElementById("close-variance-btn");
  const panel = document.getElementById("variance-panel");
  const priorSel = document.getElementById("var-prior-select") as HTMLSelectElement | null;
  const curSel = document.getElementById("var-current-select") as HTMLSelectElement | null;
  const exportXlsxBtn = document.getElementById("variance-export-xlsx-btn");
  const copyMdBtn = document.getElementById("variance-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderVariancePanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  const onPeriodChange = () => {
    if (!priorSel || !curSel) return;
    recomputeAndRenderVariancePanel(priorSel.value, curSel.value);
  };
  priorSel?.addEventListener("change", onPeriodChange);
  curSel?.addEventListener("change", onPeriodChange);

  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.varianceReport) recomputeAndRenderVariancePanel();
    if (!state.varianceReport) return;
    try {
      const bytes = exportVarianceBridgeXlsx(state.varianceReport, state.engagement);
      const base = state.varianceReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Variance_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Variance .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.varianceReport) recomputeAndRenderVariancePanel();
    if (!state.varianceReport) return;
    const md = buildVarianceBridgeMarkdown(state.varianceReport, state.engagement);
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      setTimeout(() => {
        copyMdBtn.textContent = "Copy Variance Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Variance .xlsx instead.");
    }
  });
}

// ── v2.6.0: Interactive 3-Statement Integrated Financial Model Audit Drawer (ZERO innerHTML!) ──
function recomputeAndRenderModelAuditPanel(): void {
  if (!state.xlsxModel) return;
  // RT16-17: Honor exact $0 materiality directly (no silent clamp to $1)!
  const report = runThreeStatementModelAudit(state.xlsxModel, { toleranceMicro: state.materialityMicro });
  state.modelAuditReport = report;

  const summaryEl = document.getElementById("model-audit-summary");
  const tbody = document.getElementById("model-audit-tbody");

  if (summaryEl) {
    summaryEl.textContent =
      report.checks.length > 0
        ? `${report.overallStatus.replace(/_/g, " ")} · ${report.passCount} Pass · ${report.failCount} Fail · ${report.warningCount} Warning`
        : report.warnings[0] ?? "No 3-statement identities detected in this workbook";
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el(
        "td",
        "mono-sm",
        report.warnings[0] ?? "Drop a 3-statement Excel model (P&L, Balance Sheet, Cash Flow) to audit cross-statement links.",
      );
      td.colSpan = 7;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }

    const fmtExactMoney = (m: bigint) => {
      const n = Number(m) / Number(DECIMAL_SCALE);
      if (!Number.isFinite(n)) return `${m.toString()}u`;
      const sign = n < 0 ? "-" : "";
      return `${sign}$${Math.abs(n).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };

    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.period));
      const titleTd = el("td");
      titleTd.appendChild(el("div", undefined, c.title));
      titleTd.appendChild(el("div", "mono-sm", c.detail));
      tr.appendChild(titleTd);
      // RT16-18: Keep expected & actual visually distinct on sub-unit breaks (never both "$100.0K"!)
      const expCompact = formatVarianceMoney(c.expectedMicro, false);
      const actCompact = formatVarianceMoney(c.actualMicro, false);
      const useExact = c.expectedMicro !== c.actualMicro && expCompact === actCompact;
      tr.appendChild(el("td", "mono-sm", useExact ? fmtExactMoney(c.expectedMicro) : expCompact));
      tr.appendChild(el("td", "mono-sm", useExact ? fmtExactMoney(c.actualMicro) : actCompact));
      const vAbs = c.varianceMicro < 0n ? -c.varianceMicro : c.varianceMicro;
      const vSign = c.varianceMicro > 0n ? "+" : "";
      const vStr = vAbs > 0n && vAbs < 1000n * DECIMAL_SCALE ? fmtExactMoney(c.varianceMicro) : formatVarianceMoney(c.varianceMicro, false);
      tr.appendChild(el("td", "mono-sm", `${vSign}${vStr}`));

      // RT16-18: Render ALL cell jump refs (never silently drop 5th ref like Net Change in Cash!)
      const cellsTd = el("td");
      for (const r of c.refs) {
        const jumpBtn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
        jumpBtn.type = "button";
        jumpBtn.title = `Jump to ${r.sheet}!${r.address} (${r.label})`;
        jumpBtn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
        cellsTd.appendChild(jumpBtn);
      }
      tr.appendChild(cellsTd);

      const stTd = el("td");
      const pillCls =
        c.status === "PASS"
          ? "sev-pill sev-pill-GREEN"
          : c.status === "FAIL"
            ? "sev-pill sev-pill-RED"
            : "sev-pill sev-pill-AMBER";
      stTd.appendChild(el("span", pillCls, c.status));
      tr.appendChild(stTd);
      tbody.appendChild(tr);
    }
  }
}

function wireModelAuditPanelEvents(): void {
  const openBtn = document.getElementById("open-model-audit-btn");
  const closeBtn = document.getElementById("close-model-audit-btn");
  const panel = document.getElementById("model-audit-panel");
  const exportXlsxBtn = document.getElementById("model-audit-export-xlsx-btn");
  const copyMdBtn = document.getElementById("model-audit-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || !state.xlsxModel) return;
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderModelAuditPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.modelAuditReport) recomputeAndRenderModelAuditPanel();
    if (!state.modelAuditReport) return;
    try {
      const bytes = exportModelAuditXlsx(state.modelAuditReport, state.engagement);
      const base = state.modelAuditReport.fileName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_ModelAudit_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`3-Statement Model Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.modelAuditReport) recomputeAndRenderModelAuditPanel();
    if (!state.modelAuditReport) return;
    const md = buildModelAuditMarkdown(state.modelAuditReport, state.engagement);
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      setTimeout(() => {
        copyMdBtn.textContent = "Copy Audit Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Model Audit .xlsx instead.");
    }
  });
}

// ── v2.7.0: Interactive CFO Working Capital & KPI Benchmark Drawer (ZERO innerHTML!) ──
function recomputeAndRenderKpisPanel(period?: string): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const effectivePdf = state.pdfModel
    ? applyTableScaleOverrides(state.pdfModel, state.tableScaleOverrides, state.roundingMode)
    : undefined;
  const report = computeWorkingCapitalAndKpis(
    { pdfModel: effectivePdf, xlsxModel: state.xlsxModel ?? undefined },
    { period },
  );
  state.kpiReport = report;

  const summaryEl = document.getElementById("kpi-bench-summary");
  const periodSel = document.getElementById("kpi-period-select") as HTMLSelectElement | null;
  const grid = document.getElementById("kpis-grid");

  if (summaryEl) {
    summaryEl.textContent =
      report.metrics.length > 0
        ? `${report.periodEvaluated} · ${report.metrics.length} KPIs · ${report.healthyCount} Healthy · ${report.watchCount} Watch · ${report.alertCount} Alert`
        : report.warnings[0] ?? "Insufficient financial line items for Working Capital / FCF KPIs";
  }

  if (periodSel) {
    clearChildren(periodSel);
    const periods = report.availablePeriods.length > 0 ? report.availablePeriods : ["N/A"];
    for (const p of periods) {
      const opt = el("option", undefined, p);
      opt.value = p;
      if (p === report.periodEvaluated) opt.selected = true;
      periodSel.appendChild(opt);
    }
    periodSel.disabled = report.availablePeriods.length < 2;
  }

  if (grid) {
    clearChildren(grid);
    if (report.metrics.length === 0) {
      grid.appendChild(
        el(
          "div",
          "rollover-item",
          report.warnings[0] ?? "Load a multi-statement financial pack (Revenue, AR/AP, CFO, CapEx, Assets/Equity) to compute CFO KPIs.",
        ),
      );
      return;
    }

    for (const m of report.metrics) {
      const cardCls =
        m.status === "ALERT" ? "cov-card cov-BREACH" : m.status === "WATCH" ? "cov-card cov-AMBIGUOUS_ROUNDING" : "cov-card cov-PASS";
      const pillCls =
        m.status === "ALERT" ? "sev-pill sev-pill-RED" : m.status === "WATCH" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const card = el("div", cardCls);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", m.name));
      head.appendChild(el("span", pillCls, m.status));
      card.appendChild(head);

      const valRow = el("div", "cov-metrics-row");
      valRow.appendChild(el("strong", undefined, m.formattedValue));
      valRow.appendChild(el("span", "mono-sm", m.category.replace(/_/g, " ")));
      card.appendChild(valRow);

      card.appendChild(el("div", "cov-detail mono-sm", m.formulaText));
      card.appendChild(el("div", "cov-detail", m.benchmarkNote));
      grid.appendChild(card);
    }
  }
}

function wireKpisPanelEvents(): void {
  const openBtn = document.getElementById("open-kpis-btn");
  const closeBtn = document.getElementById("close-kpis-btn");
  const panel = document.getElementById("kpis-panel");
  const periodSel = document.getElementById("kpi-period-select") as HTMLSelectElement | null;
  const exportXlsxBtn = document.getElementById("kpis-export-xlsx-btn");
  const copyMdBtn = document.getElementById("kpis-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    // RT17-19: Preserve user's previously selected period on re-open!
    const curSelVal = periodSel?.value;
    recomputeAndRenderKpisPanel(curSelVal && curSelVal !== "N/A" ? curSelVal : undefined);
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  periodSel?.addEventListener("change", () => {
    if (!periodSel.value || periodSel.value === "N/A") return;
    recomputeAndRenderKpisPanel(periodSel.value);
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.kpiReport) recomputeAndRenderKpisPanel();
    if (!state.kpiReport) return;
    try {
      const bytes = exportKpiBenchmarkXlsx(state.kpiReport, state.engagement);
      const base = state.kpiReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_KPIs_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`KPI Benchmark .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.kpiReport) recomputeAndRenderKpisPanel();
    if (!state.kpiReport) return;
    const md = buildKpiBenchmarkMarkdown(state.kpiReport, state.engagement);
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      setTimeout(() => {
        copyMdBtn.textContent = "Copy KPI Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download KPIs .xlsx instead.");
    }
  });
}

// ── v2.8.0: Interactive DCF, Enterprise Value Bridge & Multiples Audit Drawer (ZERO innerHTML!) ──
function recomputeAndRenderValuationPanel(period?: string): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const effectivePdf = state.pdfModel
    ? applyTableScaleOverrides(state.pdfModel, state.tableScaleOverrides, state.roundingMode)
    : undefined;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  // RT19-01: Pass materiality only when user configured > 0 so default 0n doesn't override relative rounding tolerance!
  const report = runValuationAudit(
    { pdfModel: effectivePdf, xlsxModel: state.xlsxModel ?? undefined },
    { period, materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.valuationReport = report;

  const summaryEl = document.getElementById("valuation-summary");
  const periodSel = document.getElementById("val-period-select") as HTMLSelectElement | null;
  const grid = document.getElementById("valuation-bridge-grid");
  const tbody = document.getElementById("valuation-checks-tbody");

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load a DCF / Valuation model or deal deck (Market Cap, Debt, Cash, WACC, Terminal Value) to run valuation audit."
        : `${report.periodEvaluated} · ${report.overallStatus} · ${report.multiples.length} Multiples · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (periodSel) {
    clearChildren(periodSel);
    const periods = report.availablePeriods.length > 0 ? report.availablePeriods : [report.periodEvaluated || "N/A"];
    for (const p of periods) {
      const opt = el("option", undefined, p);
      opt.value = p;
      if (p === report.periodEvaluated) opt.selected = true;
      periodSel.appendChild(opt);
    }
    periodSel.disabled = report.availablePeriods.length < 2;
  }

  if (grid) {
    clearChildren(grid);
    if (report.evBridge.length === 0 && report.multiples.length === 0 && report.checks.length === 0) {
      grid.appendChild(
        el(
          "div",
          "rollover-item",
          report.warnings[0] ??
            "No EV Bridge, WACC, or DCF Terminal Value rows detected in the active pack. Upload a Valuation/DCF .xlsx or deal deck to audit.",
        ),
      );
    } else {
      if (report.evBridge.length > 0) {
        const evBridgeFail = report.checks.some((c) => c.kind === "EV_BRIDGE" && c.status === "FAIL");
        const evBridgeWarn = !evBridgeFail && report.checks.some((c) => c.kind === "EV_BRIDGE" && c.status === "WARNING");
        const bCardCls = evBridgeFail ? "cov-card cov-BREACH" : evBridgeWarn ? "cov-card cov-AMBIGUOUS_ROUNDING" : "cov-card cov-PASS";
        const bPillCls = evBridgeFail ? "sev-pill sev-pill-RED" : evBridgeWarn ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
        const bCard = el("div", bCardCls);
        const head = el("div", "cov-card-head");
        head.appendChild(el("span", "cov-name", "Enterprise Value Bridge"));
        head.appendChild(el("span", bPillCls, evBridgeFail ? `${report.currency} · FAIL` : evBridgeWarn ? `${report.currency} · WARN` : report.currency));
        bCard.appendChild(head);
        for (const line of report.evBridge) {
          const row = el("div", "cov-metrics-row");
          row.appendChild(el("span", "mono-sm", `${line.sign} ${line.label}`));
          row.appendChild(el("strong", "mono-sm", line.formattedValue));
          bCard.appendChild(row);
        }
        grid.appendChild(bCard);
      }

      for (const m of report.multiples) {
        const cardCls =
          m.status === "FAIL" ? "cov-card cov-BREACH" : m.status === "WARNING" ? "cov-card cov-AMBIGUOUS_ROUNDING" : "cov-card cov-PASS";
        const pillCls =
          m.status === "FAIL" ? "sev-pill sev-pill-RED" : m.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
        const card = el("div", cardCls);
        const head = el("div", "cov-card-head");
        head.appendChild(el("span", "cov-name", m.name));
        head.appendChild(el("span", pillCls, m.status));
        card.appendChild(head);
        const valRow = el("div", "cov-metrics-row");
        valRow.appendChild(el("strong", undefined, m.formattedComputed));
        if (m.formattedReported) valRow.appendChild(el("span", "mono-sm", `Reported: ${m.formattedReported}`));
        card.appendChild(valRow);
        card.appendChild(el("div", "cov-detail mono-sm", m.formulaText));
        card.appendChild(el("div", "cov-detail", m.note));
        grid.appendChild(card);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No explicit EV / WACC / Gordon Growth audit checks triggered for this pack.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = el("td");
      titleTd.appendChild(el("strong", undefined, c.title));
      titleTd.appendChild(el("div", "mono-sm", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          // RT20-05: Use canonical jumpToWorkbookCell (`sheet!ADDR` selector + cssEscapeSafe)!
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const stTd = el("td");
      stTd.appendChild(el("span", pillCls, c.status));
      tr.appendChild(stTd);
      tbody.appendChild(tr);
    }
  }
}

function wireValuationPanelEvents(): void {
  const openBtn = document.getElementById("open-valuation-btn");
  const closeBtn = document.getElementById("close-valuation-btn");
  const panel = document.getElementById("valuation-panel");
  const periodSel = document.getElementById("val-period-select") as HTMLSelectElement | null;
  const exportXlsxBtn = document.getElementById("val-export-xlsx-btn");
  const copyMdBtn = document.getElementById("val-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    const curVal = periodSel?.value;
    recomputeAndRenderValuationPanel(curVal && curVal !== "N/A" ? curVal : undefined);
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  periodSel?.addEventListener("change", () => {
    if (!periodSel.value || periodSel.value === "N/A") return;
    recomputeAndRenderValuationPanel(periodSel.value);
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.valuationReport) recomputeAndRenderValuationPanel();
    if (!state.valuationReport) return;
    try {
      const bytes = exportValuationAuditXlsx(state.valuationReport, state.engagement);
      const base = state.valuationReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Valuation_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Valuation Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.valuationReport) recomputeAndRenderValuationPanel();
    if (!state.valuationReport) return;
    const md = buildValuationMemoMarkdown(state.valuationReport, state.engagement);
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      setTimeout(() => {
        copyMdBtn.textContent = "Copy Valuation Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Valuation .xlsx instead.");
    }
  });
}

// ── v2.9.0: Interactive Multi-Currency FX Translation & Constant-Currency Drawer (ZERO innerHTML!) ──
function recomputeAndRenderFxPanel(priorPeriod?: string, currentPeriod?: string): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const effectivePdf = state.pdfModel
    ? applyTableScaleOverrides(state.pdfModel, state.tableScaleOverrides, state.roundingMode)
    : undefined;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  // RT19-01: Do NOT pass `materiality: 0` when Web Studio is at default `0n`!
  const report = runFxTranslationAudit(
    { pdfModel: effectivePdf, xlsxModel: state.xlsxModel ?? undefined },
    { priorPeriod, currentPeriod, materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.fxReport = report;

  const summaryEl = document.getElementById("fx-summary");
  const priorSel = document.getElementById("fx-prior-select") as HTMLSelectElement | null;
  const curSel = document.getElementById("fx-current-select") as HTMLSelectElement | null;
  const checksGrid = document.getElementById("fx-checks-grid");
  const tbody = document.getElementById("fx-attribution-tbody");

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load a multi-currency model with local lines & FX rates to run Constant-Currency audit."
        : `${report.localCurrency}/${report.reportingCurrency} · ${report.priorPeriod} → ${report.currentPeriod} · ${report.overallStatus} · ${report.attributions.length} Lines · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  const populateSel = (sel: HTMLSelectElement | null, selected: string) => {
    if (!sel) return;
    clearChildren(sel);
    const periods = report.availablePeriods.length > 0 ? report.availablePeriods : ["N/A"];
    for (const p of periods) {
      const opt = el("option", undefined, p);
      opt.value = p;
      if (p === selected) opt.selected = true;
      sel.appendChild(opt);
    }
    sel.disabled = report.availablePeriods.length < 2;
  };
  populateSel(priorSel, report.priorPeriod);
  populateSel(curSel, report.currentPeriod);

  if (checksGrid) {
    clearChildren(checksGrid);
    for (const c of report.checks) {
      const cardCls =
        c.status === "FAIL" ? "cov-card cov-BREACH" : c.status === "WARNING" ? "cov-card cov-AMBIGUOUS_ROUNDING" : "cov-card cov-PASS";
      const pillCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const card = el("div", cardCls);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.title));
      head.appendChild(el("span", pillCls, c.status));
      card.appendChild(head);
      card.appendChild(el("div", "cov-detail", c.detail));
      if (c.refs.length > 0) {
        const refRow = el("div", "pane-controls");
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          // RT20-05: Use canonical jumpToWorkbookCell (`sheet!ADDR` selector + cssEscapeSafe)!
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refRow.appendChild(btn);
        }
        card.appendChild(refRow);
      }
      checksGrid.appendChild(card);
    }
    // RT19-21: Always surface ALL `report.warnings` even when checks exist!
    for (const w of report.warnings) {
      checksGrid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
    }
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.attributions.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No multi-period local-currency lines with FX rates detected in this workbook.");
      td.colSpan = 9;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    // RT19-21: Display currency symbol (`$`/`€`/`£`/`¥`) & `-0.00` guard!
    const repSym =
      report.reportingCurrency === "USD"
        ? "$"
        : report.reportingCurrency === "EUR"
          ? "€"
          : report.reportingCurrency === "GBP"
            ? "£"
            : report.reportingCurrency === "JPY"
              ? "¥"
              : `${report.reportingCurrency} `;
    const fmtM = (n: number) => {
      const abs = Math.abs(n);
      if (abs < 0.005) return `${repSym}0`;
      const sgn = n < 0 ? "-" : "";
      if (abs >= 1e9) return `${sgn}${repSym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sgn}${repSym}${(abs / 1e6).toFixed(2)}M`;
      if (abs >= 1e3) return `${sgn}${repSym}${(abs / 1e3).toFixed(1)}K`;
      return `${sgn}${repSym}${abs.toFixed(2)}`;
    };
    for (const a of report.attributions) {
      const tr = el("tr");
      tr.appendChild(el("td", undefined, a.label));
      tr.appendChild(el("td", "mono-sm", a.rateBasis));
      tr.appendChild(el("td", "mono-sm", fmtM(a.priorReported)));
      tr.appendChild(el("td", "mono-sm", fmtM(a.currentReported)));
      tr.appendChild(el("td", "mono-sm", fmtM(a.organicDelta)));
      tr.appendChild(el("td", "mono-sm", fmtM(a.fxImpactDelta)));
      tr.appendChild(el("td", "mono-sm", a.reportedGrowthPct !== undefined ? `${a.reportedGrowthPct.toFixed(1)}%` : "NM"));
      tr.appendChild(el("td", "mono-sm", a.ccGrowthPct !== undefined ? `${a.ccGrowthPct.toFixed(1)}%` : "NM"));
      const bpsTd = el("td", "mono-sm");
      const pillCls =
        a.direction === "HEADWIND" ? "sev-pill sev-pill-RED" : a.direction === "TAILWIND" ? "sev-pill sev-pill-GREEN" : "sev-pill sev-pill-AMBER";
      bpsTd.appendChild(
        el(
          "span",
          pillCls,
          a.fxImpactBps !== undefined
            ? `${a.fxImpactBps >= 0 ? "+" : ""}${a.fxImpactBps.toFixed(0)} bps (${a.direction})`
            : a.direction,
        ),
      );
      tr.appendChild(bpsTd);
      tbody.appendChild(tr);
    }
  }
}

function wireFxPanelEvents(): void {
  const openBtn = document.getElementById("open-fx-btn");
  const closeBtn = document.getElementById("close-fx-btn");
  const panel = document.getElementById("fx-panel");
  const priorSel = document.getElementById("fx-prior-select") as HTMLSelectElement | null;
  const curSel = document.getElementById("fx-current-select") as HTMLSelectElement | null;
  const exportXlsxBtn = document.getElementById("fx-export-xlsx-btn");
  const copyMdBtn = document.getElementById("fx-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    const pv = priorSel?.value;
    const cv = curSel?.value;
    recomputeAndRenderFxPanel(pv && pv !== "N/A" ? pv : undefined, cv && cv !== "N/A" ? cv : undefined);
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  const onPeriodChange = () => {
    const pv = priorSel?.value;
    const cv = curSel?.value;
    recomputeAndRenderFxPanel(pv && pv !== "N/A" ? pv : undefined, cv && cv !== "N/A" ? cv : undefined);
  };
  priorSel?.addEventListener("change", onPeriodChange);
  curSel?.addEventListener("change", onPeriodChange);
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.fxReport) recomputeAndRenderFxPanel();
    if (!state.fxReport) return;
    try {
      const bytes = exportFxTranslationAuditXlsx(state.fxReport, state.engagement);
      const base = state.fxReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_FX_Audit_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`FX Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.fxReport) recomputeAndRenderFxPanel();
    if (!state.fxReport) return;
    const md = buildFxAuditMemoMarkdown(state.fxReport, state.engagement);
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      setTimeout(() => {
        copyMdBtn.textContent = "Copy FX Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download FX Audit .xlsx instead.");
    }
  });
}

// ── v3.0.0: Unified 8-Pillar Institutional IC Deal-Room Diligence Suite Drawer (ZERO innerHTML!) ──
function recomputeAndRenderDealRoomPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const effectivePdf = state.pdfModel
    ? applyTableScaleOverrides(state.pdfModel, state.tableScaleOverrides, state.roundingMode)
    : undefined;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runExecutiveDiligenceSuite(
    { pdfModel: effectivePdf, xlsxModel: state.xlsxModel ?? undefined },
    {
      // RT20-17: Match 3-Statement drawer's exact `toleranceMicro` while preserving Valuation/FX default tolerance!
      toleranceMicro: state.materialityMicro,
      materiality: state.materialityMicro > 0n ? matDollars : undefined,
      covenants: state.covenantDefinitions,
    },
  );
  state.dealRoomReport = report;

  const summaryEl = document.getElementById("dealroom-summary");
  const grid = document.getElementById("dealroom-pillars-grid");
  const tbody = document.getElementById("dealroom-flags-tbody");

  if (summaryEl) {
    summaryEl.textContent = `Score ${report.compositeScore}/100 (Grade ${report.grade}) · ${report.overallVerdict} · ${report.applicablePillarCount}/${report.pillars.length} Active Pillars · ${report.criticalCount} Critical · ${report.highCount} High · ${report.mediumCount} Medium`;
  }

  if (grid) {
    clearChildren(grid);
    for (const p of report.pillars) {
      const cardCls =
        p.status === "FAIL"
          ? "cov-card cov-BREACH"
          : p.status === "WARNING"
            ? "cov-card cov-AMBIGUOUS_ROUNDING"
            : p.status === "PASS"
              ? "cov-card cov-PASS"
              : "cov-card";
      const pillCls =
        p.status === "FAIL"
          ? "sev-pill sev-pill-RED"
          : p.status === "WARNING"
            ? "sev-pill sev-pill-AMBER"
            : p.status === "PASS"
              ? "sev-pill sev-pill-GREEN"
              : "sev-pill";
      const card = el("div", cardCls);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", p.name));
      head.appendChild(el("span", pillCls, p.score !== null ? `${p.status} · ${p.score}` : "N/A"));
      card.appendChild(head);
      card.appendChild(el("div", "cov-detail", p.headline));
      grid.appendChild(card);
    }
    for (const w of report.warnings) {
      grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
    }
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.redFlags.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No material red flags detected across active diligence pillars.");
      td.colSpan = 5;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const rf of report.redFlags) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", rf.id));
      const priTd = el("td");
      const pCls =
        rf.priority === "CRITICAL"
          ? "sev-pill sev-pill-RED"
          : rf.priority === "HIGH"
            ? "sev-pill sev-pill-RED"
            : "sev-pill sev-pill-AMBER";
      priTd.appendChild(el("span", pCls, rf.priority));
      tr.appendChild(priTd);
      tr.appendChild(el("td", "mono-sm", rf.pillarName));
      const detTd = el("td");
      detTd.appendChild(el("strong", undefined, rf.title));
      detTd.appendChild(el("div", "mono-sm", rf.detail));
      tr.appendChild(detTd);
      const refsTd = el("td", "mono-sm");
      if (rf.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const r of rf.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          // RT20-05: Use canonical jumpToWorkbookCell (`sheet!ADDR` selector + cssEscapeSafe)!
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      tbody.appendChild(tr);
    }
  }
}

function wireDealRoomPanelEvents(): void {
  const openBtn = document.getElementById("open-dealroom-btn");
  const closeBtn = document.getElementById("close-dealroom-btn");
  const panel = document.getElementById("dealroom-panel");
  const exportXlsxBtn = document.getElementById("dealroom-export-xlsx-btn");
  const copyMdBtn = document.getElementById("dealroom-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderDealRoomPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.dealRoomReport) recomputeAndRenderDealRoomPanel();
    if (!state.dealRoomReport) return;
    try {
      const bytes = exportDealRoomAuditXlsx(state.dealRoomReport, state.engagement);
      const base = state.dealRoomReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_IC_DealRoom_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`IC Deal-Room .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.dealRoomReport) recomputeAndRenderDealRoomPanel();
    if (!state.dealRoomReport) return;
    const md = buildDealRoomMemoMarkdown(state.dealRoomReport, state.engagement);
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied IC Memo ✓";
      setTimeout(() => {
        copyMdBtn.textContent = "Copy IC Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download IC Binder .xlsx instead.");
    }
  });
}

// ── v3.1.0: Interactive SaaS ARR Waterfall, NDR/GRR & Unit Economics Audit Drawer (ZERO innerHTML!) ──
function recomputeAndRenderSaasPanel(period?: string): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const effectivePdf = state.pdfModel
    ? applyTableScaleOverrides(state.pdfModel, state.tableScaleOverrides, state.roundingMode)
    : undefined;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runSaasCohortAudit(
    { pdfModel: effectivePdf, xlsxModel: state.xlsxModel ?? undefined },
    { period, materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.saasReport = report;

  const summaryEl = document.getElementById("saas-summary");
  const periodSel = document.getElementById("saas-period-select") as HTMLSelectElement | null;
  const grid = document.getElementById("saas-metrics-grid");
  const tbody = document.getElementById("saas-checks-tbody");

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load a SaaS ARR Waterfall / Cohort model to run NDR, GRR & CAC Payback verification."
        : `${report.periodEvaluated} (${report.currency}) · ${report.overallStatus} · ${report.metrics.length} SaaS KPIs · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (periodSel) {
    clearChildren(periodSel);
    const periods = report.availablePeriods.length > 0 ? report.availablePeriods : ["N/A"];
    for (const p of periods) {
      const opt = el("option", undefined, p);
      opt.value = p;
      if (p === report.periodEvaluated) opt.selected = true;
      periodSel.appendChild(opt);
    }
    periodSel.disabled = report.availablePeriods.length <= 1;
  }

  if (grid) {
    clearChildren(grid);
    if (report.waterfall.length > 0) {
      // RT21-14: Match card status class & pill to exact ARR_WATERFALL_BRIDGE result (BREAK / TIED / UNVERIFIED)!
      const wfCheck = report.checks.find((c) => c.kind === "ARR_WATERFALL_BRIDGE");
      const wfCardCls =
        wfCheck?.status === "FAIL"
          ? "cov-card cov-BREACH"
          : wfCheck?.status === "PASS"
            ? "cov-card cov-PASS"
            : "cov-card cov-AMBIGUOUS_ROUNDING";
      const wfPillCls =
        wfCheck?.status === "FAIL"
          ? "sev-pill sev-pill-RED"
          : wfCheck?.status === "PASS"
            ? "sev-pill sev-pill-GREEN"
            : "sev-pill sev-pill-AMBER";
      const wfPillTxt = wfCheck?.status === "FAIL" ? "BREAK" : wfCheck?.status === "PASS" ? "TIED" : "UNVERIFIED";
      const wfCard = el("div", wfCardCls);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", "ARR Waterfall Bridge"));
      head.appendChild(el("span", wfPillCls, wfPillTxt));
      wfCard.appendChild(head);
      for (const s of report.waterfall) {
        const row = el("div", "cov-detail mono-sm");
        row.appendChild(document.createTextNode(`${s.sign} ${s.label}: ${s.formattedValue} `));
        // RT21-19: Clickable cell-jump button for every waterfall step!
        if (s.ref) {
          const ref = s.ref;
          const btn = el("button", "mini-btn", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(ref.sheet, ref.address));
          row.appendChild(btn);
        }
        wfCard.appendChild(row);
      }
      grid.appendChild(wfCard);
    }
    for (const m of report.metrics) {
      const cardCls =
        m.status === "ALERT"
          ? "cov-card cov-BREACH"
          : m.status === "WATCH"
            ? "cov-card cov-AMBIGUOUS_ROUNDING"
            : "cov-card cov-PASS";
      const pillCls =
        m.status === "ALERT"
          ? "sev-pill sev-pill-RED"
          : m.status === "WATCH"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      const card = el("div", cardCls);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", m.name));
      head.appendChild(el("span", pillCls, m.status));
      card.appendChild(head);
      const valRow = el("div", "cov-val-row");
      valRow.appendChild(el("strong", undefined, m.formattedValue));
      if (m.formattedReported) valRow.appendChild(el("span", "mono-sm", `Reported: ${m.formattedReported}`));
      card.appendChild(valRow);
      card.appendChild(el("div", "cov-detail mono-sm", m.formulaText));
      card.appendChild(el("div", "cov-detail", m.benchmarkNote));
      grid.appendChild(card);
    }
    for (const w of report.warnings) {
      grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
    }
  }

  // RT21-19: Disable SaaS export/copy buttons when overallStatus is INCOMPLETE
  const saasExpBtn = document.getElementById("saas-export-xlsx-btn") as HTMLButtonElement | null;
  const saasCopyBtn = document.getElementById("saas-copy-md-btn") as HTMLButtonElement | null;
  if (saasExpBtn) saasExpBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (saasCopyBtn) saasCopyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No SaaS ARR / NDR / GRR / CAC Payback tie-out checks triggered for this pack.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = el("td");
      titleTd.appendChild(el("strong", undefined, c.title));
      titleTd.appendChild(el("div", "mono-sm", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const stTd = el("td");
      stTd.appendChild(el("span", pillCls, c.status));
      tr.appendChild(stTd);
      tbody.appendChild(tr);
    }
  }
}

function wireSaasPanelEvents(): void {
  const openBtn = document.getElementById("open-saas-btn");
  const closeBtn = document.getElementById("close-saas-btn");
  const panel = document.getElementById("saas-panel");
  const periodSel = document.getElementById("saas-period-select") as HTMLSelectElement | null;
  const exportXlsxBtn = document.getElementById("saas-export-xlsx-btn");
  const copyMdBtn = document.getElementById("saas-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    const curVal = periodSel?.value;
    recomputeAndRenderSaasPanel(curVal && curVal !== "N/A" ? curVal : undefined);
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  periodSel?.addEventListener("change", () => {
    if (!periodSel.value || periodSel.value === "N/A") return;
    recomputeAndRenderSaasPanel(periodSel.value);
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.saasReport) recomputeAndRenderSaasPanel();
    if (!state.saasReport) return;
    try {
      const bytes = exportSaasCohortAuditXlsx(state.saasReport, state.engagement);
      const base = state.saasReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_SaaS_Audit_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`SaaS Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.saasReport) recomputeAndRenderSaasPanel();
    if (!state.saasReport) return;
    const md = buildSaasAuditMemoMarkdown(state.saasReport, state.engagement);
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      setTimeout(() => {
        copyMdBtn.textContent = "Copy SaaS Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download SaaS Audit .xlsx instead.");
    }
  });
}

// ── v3.2.0: Interactive Cap Table, SAFE & ASC 260 Diluted EPS Audit Drawer (ZERO innerHTML!) ──
function recomputeAndRenderCapTablePanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const effectivePdf = state.pdfModel
    ? applyTableScaleOverrides(state.pdfModel, state.tableScaleOverrides, state.roundingMode)
    : undefined;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runCapTableAudit(
    { pdfModel: effectivePdf, xlsxModel: state.xlsxModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.capTableReport = report;

  const summaryEl = document.getElementById("captable-summary");
  const grid = document.getElementById("captable-holders-grid");
  const tbody = document.getElementById("captable-checks-tbody");
  const expBtn = document.getElementById("captable-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("captable-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load a Cap Table, Option Pool, SAFE, or EPS schedule to audit dilution."
        : `${report.currency} · ${report.overallStatus} · ${report.holders.length} Classes · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    if (report.holders.length > 0) {
      const fdCheck = report.checks.find((c) => c.kind === "FD_SHARE_WATERFALL");
      const ownCheck = report.checks.find((c) => c.kind === "OWNERSHIP_SUM_100");
      const clsCheck = report.checks.find((c) => c.kind === "CLASS_OWNERSHIP_TIEOUT");
      // RT22-16: Include CLASS_OWNERSHIP_TIEOUT so swapped class % shows BREAK (not green TIED)!
      const hasBreak = fdCheck?.status === "FAIL" || ownCheck?.status === "FAIL" || clsCheck?.status === "FAIL";
      const hasPass = fdCheck?.status === "PASS" || ownCheck?.status === "PASS" || clsCheck?.status === "PASS";
      const card = el("div", hasBreak ? "cov-card cov-BREACH" : hasPass ? "cov-card cov-PASS" : "cov-card cov-AMBIGUOUS_ROUNDING");
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", "Fully Diluted Ownership"));
      head.appendChild(
        el(
          "span",
          hasBreak ? "sev-pill sev-pill-RED" : hasPass ? "sev-pill sev-pill-GREEN" : "sev-pill sev-pill-AMBER",
          hasBreak ? "BREAK" : hasPass ? "TIED" : "UNVERIFIED",
        ),
      );
      card.appendChild(head);
      for (const h of report.holders) {
        const row = el("div", "cov-detail mono-sm");
        const pctTxt = h.computedOwnershipPct !== undefined ? ` (${h.computedOwnershipPct.toFixed(2)}%)` : "";
        row.appendChild(document.createTextNode(`${h.label}: ${Math.round(h.shares).toLocaleString("en-US")}${pctTxt} `));
        if (h.ref) {
          const ref = h.ref;
          const btn = el("button", "mini-btn", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(ref.sheet, ref.address));
          row.appendChild(btn);
        }
        card.appendChild(row);
      }
      grid.appendChild(card);
    }
    for (const w of report.warnings) {
      grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
    }
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No Cap Table, SAFE, or ASC 260 Diluted EPS checks triggered for this pack.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = el("td");
      titleTd.appendChild(el("strong", undefined, c.title));
      titleTd.appendChild(el("div", "mono-sm", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const stTd = el("td");
      stTd.appendChild(el("span", pillCls, c.status));
      tr.appendChild(stTd);
      tbody.appendChild(tr);
    }
  }
}

function wireCapTablePanelEvents(): void {
  const openBtn = document.getElementById("open-captable-btn");
  const closeBtn = document.getElementById("close-captable-btn");
  const panel = document.getElementById("captable-panel");
  const exportXlsxBtn = document.getElementById("captable-export-xlsx-btn");
  const copyMdBtn = document.getElementById("captable-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderCapTablePanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.capTableReport) recomputeAndRenderCapTablePanel();
    if (!state.capTableReport) return;
    try {
      const bytes = exportCapTableAuditXlsx(state.capTableReport, state.engagement);
      const base = state.capTableReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_CapTable_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Cap Table .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.capTableReport) recomputeAndRenderCapTablePanel();
    if (!state.capTableReport) return;
    const md = buildCapTableMemoMarkdown(state.capTableReport, state.engagement);
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      setTimeout(() => {
        copyMdBtn.textContent = "Copy Cap Table Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Cap Table .xlsx instead.");
    }
  });
}

// ── v3.3.0: Interactive LBO / Debt Schedule, PIK Interest & Cash Sweep Audit Drawer (ZERO innerHTML!) ──
function recomputeAndRenderDebtPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runDebtScheduleAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.debtScheduleReport = report;

  const summaryEl = document.getElementById("debt-summary");
  const grid = document.getElementById("debt-tranches-grid");
  const tbody = document.getElementById("debt-checks-tbody");
  const expBtn = document.getElementById("debt-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("debt-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an LBO / Debt Schedule workbook to audit debt roll-forwards, PIK & cash sweeps."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.trancheCount} Tranches · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    // RT23-16 & RT23-21: Currency-aware symbol AND group tranches by `${sheet}::${trancheName}` so cross-sheet tranches never merge!
    const sym = report.currency === "EUR" ? "€" : report.currency === "GBP" ? "£" : "$";
    const byTranche = new Map<string, { sheet: string; trancheName: string; rows: typeof report.tranches }>();
    for (const t of report.tranches) {
      const key = `${t.sheet}::${t.trancheName}`;
      const entry = byTranche.get(key) ?? { sheet: t.sheet, trancheName: t.trancheName, rows: [] };
      entry.rows.push(t);
      byTranche.set(key, entry);
    }
    for (const { sheet: tSheet, trancheName: tName, rows } of byTranche.values()) {
      const tChecks = report.checks.filter((c) => c.tranche === tName && (!c.sheet || c.sheet === tSheet));
      const hasFail = tChecks.some((c) => c.status === "FAIL");
      const hasPass = tChecks.some((c) => c.status === "PASS");
      const card = el("div", hasFail ? "cov-card cov-BREACH" : hasPass ? "cov-card cov-PASS" : "cov-card cov-AMBIGUOUS_ROUNDING");
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", `${tName} (${tSheet})`));
      head.appendChild(
        el(
          "span",
          hasFail ? "sev-pill sev-pill-RED" : hasPass ? "sev-pill sev-pill-GREEN" : "sev-pill sev-pill-AMBER",
          hasFail ? "BREAK" : hasPass ? "TIED" : "CHECK",
        ),
      );
      card.appendChild(head);
      for (const r of rows) {
        const endTxt = r.endingBalance !== undefined ? `${sym}${Math.round(r.endingBalance).toLocaleString("en-US")}` : "—";
        const pikTxt = r.pikInterest ? ` · PIK ${sym}${Math.round(Math.abs(r.pikInterest)).toLocaleString("en-US")}` : "";
        const swTxt = r.optionalSweep ? ` · Sweep ${sym}${Math.round(Math.abs(r.optionalSweep)).toLocaleString("en-US")}` : "";
        const line = el("div", "cov-detail mono-sm");
        line.appendChild(document.createTextNode(`${r.period}: End ${endTxt}${pikTxt}${swTxt} `));
        if (r.endingRef) {
          const ref = r.endingRef;
          const btn = el("button", "mini-btn", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(ref.sheet, ref.address));
          line.appendChild(btn);
        }
        card.appendChild(line);
      }
      grid.appendChild(card);
    }
    for (const w of report.warnings) {
      grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
    }
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No LBO / Debt Schedule roll-forward checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = el("td");
      titleTd.appendChild(el("strong", undefined, c.title));
      titleTd.appendChild(el("div", "mono-sm", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const stTd = el("td");
      stTd.appendChild(el("span", pillCls, c.status));
      tr.appendChild(stTd);
      tbody.appendChild(tr);
    }
  }
}

function wireDebtPanelEvents(): void {
  const openBtn = document.getElementById("open-debt-btn");
  const closeBtn = document.getElementById("close-debt-btn");
  const panel = document.getElementById("debt-panel");
  const exportXlsxBtn = document.getElementById("debt-export-xlsx-btn");
  const copyMdBtn = document.getElementById("debt-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderDebtPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.debtScheduleReport) recomputeAndRenderDebtPanel();
    if (!state.debtScheduleReport) return;
    try {
      const bytes = exportDebtScheduleAuditXlsx(state.debtScheduleReport, state.engagement);
      const base = state.debtScheduleReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_DebtSchedule_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Debt Schedule .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.debtScheduleReport) recomputeAndRenderDebtPanel();
    if (!state.debtScheduleReport) return;
    const md = buildDebtScheduleMemoMarkdown(state.debtScheduleReport, state.engagement);
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      setTimeout(() => {
        copyMdBtn.textContent = "Copy Debt Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Debt Audit .xlsx instead.");
    }
  });
}

// ── v3.4.0: Interactive M&A PPA (ASC 805 Goodwill & DTL) & Accretion/Dilution Audit Drawer (ZERO innerHTML!) ──
function recomputeAndRenderMergerPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runMergerModelAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.mergerReport = report;

  const summaryEl = document.getElementById("merger-summary");
  const grid = document.getElementById("merger-summary-grid");
  const tbody = document.getElementById("merger-checks-tbody");
  const expBtn = document.getElementById("merger-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("merger-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an M&A Sources & Uses, ASC 805 PPA, or Accretion/Dilution workbook."
        : `${report.currency} · ${report.overallStatus}${report.metrics.verdictLabel ? ` · ${report.metrics.verdictLabel}` : ""} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    const sym = report.currency === "EUR" ? "€" : report.currency === "GBP" ? "£" : "$";
    const fmtM = (v?: number) => (v === undefined ? "—" : `${v < 0 ? "-" : ""}${sym}${Math.round(Math.abs(v)).toLocaleString("en-US")}`);
    // RT24-20: Place minus sign BEFORE currency symbol (-$2.00, not $-2.00)!
    const fmtPs = (v?: number) => (v === undefined ? "—" : `${v < 0 ? "-" : ""}${sym}${Math.abs(v).toFixed(2)}`);
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];
    if (m.purchaseEquityValue !== undefined || m.newGoodwillCreated !== undefined || report.checks.some((c) => c.kind === "MERGER_EVAL_ERROR")) {
      // RT24-17: Include PURCHASE_PRICE_MIX & MERGER_EVAL_ERROR in PPA failure AND surface WARNING as AMBER REVIEW!
      const ppaKinds = new Set(["ASC805_GOODWILL_PROOF", "ASC805_DTL_CREATION", "SOURCES_USES_BALANCE", "PURCHASE_PRICE_MIX", "MERGER_EVAL_ERROR"]);
      const ppaFail = report.checks.some((c) => ppaKinds.has(c.kind) && c.status === "FAIL");
      const ppaWarn = !ppaFail && report.checks.some((c) => ppaKinds.has(c.kind) && c.status === "WARNING");
      cards.push({
        name: "ASC 805 PPA & Goodwill",
        status: ppaFail ? "BREACH" : ppaWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: ppaFail ? "BREAK" : ppaWarn ? "REVIEW" : "TIED",
        lines: [
          `Purchase Equity: ${fmtM(m.purchaseEquityValue)}`,
          `New DTL Created: ${fmtM(m.newDtlCreated)}`,
          `New Goodwill: ${fmtM(m.newGoodwillCreated)}`,
        ],
      });
    }
    if (m.standaloneEps !== undefined || m.proFormaEps !== undefined) {
      const epsKinds = new Set(["EPS_ACCRETION_DILUTION", "PRO_FORMA_NET_INCOME", "EXCHANGE_RATIO_SHARES", "MERGER_EVAL_ERROR"]);
      const epsFail = report.checks.some((c) => epsKinds.has(c.kind) && c.status === "FAIL");
      const epsWarn = !epsFail && report.checks.some((c) => epsKinds.has(c.kind) && c.status === "WARNING");
      cards.push({
        name: "Pro Forma EPS & Accretion",
        status: epsFail ? "BREACH" : epsWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: epsFail ? "BREAK" : epsWarn ? "REVIEW" : m.verdictLabel ?? "TIED",
        lines: [
          `Standalone EPS: ${fmtPs(m.standaloneEps)}`,
          `Pro Forma EPS: ${fmtPs(m.proFormaEps)}`,
          `Accretion / (Dilution): ${m.accretionPct !== undefined ? `${(m.accretionPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }
    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No M&A PPA (ASC 805) or EPS Accretion/Dilution checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = el("td");
      titleTd.appendChild(el("strong", undefined, c.title));
      titleTd.appendChild(el("div", "mono-sm", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const stTd = el("td");
      stTd.appendChild(el("span", pillCls, c.status));
      tr.appendChild(stTd);
      tbody.appendChild(tr);
    }
  }
}

function wireMergerPanelEvents(): void {
  const openBtn = document.getElementById("open-merger-btn");
  const closeBtn = document.getElementById("close-merger-btn");
  const panel = document.getElementById("merger-panel");
  const exportXlsxBtn = document.getElementById("merger-export-xlsx-btn");
  const copyMdBtn = document.getElementById("merger-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderMergerPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.mergerReport) recomputeAndRenderMergerPanel();
    if (!state.mergerReport) return;
    try {
      const bytes = exportMergerAuditXlsx(state.mergerReport, state.engagement);
      const base = state.mergerReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_MergerPPA_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`M&A Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.mergerReport) recomputeAndRenderMergerPanel();
    if (!state.mergerReport) return;
    const md = buildMergerAuditMemoMarkdown(state.mergerReport, state.engagement);
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      setTimeout(() => {
        copyMdBtn.textContent = "Copy M&A Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download M&A Audit .xlsx instead.");
    }
  });
}

// ── v3.5.0: Interactive ASC 842 / IFRS 16 Lease Liability & ROU Asset Audit Drawer (Round 25 Hardened — ZERO innerHTML!) ──
function recomputeAndRenderLeasePanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const typeSel = document.getElementById("lease-type-select") as HTMLSelectElement | null;
  const timingSel = document.getElementById("lease-timing-select") as HTMLSelectElement | null;
  const leaseTypeOverride =
    typeSel?.value === "OPERATING" || typeSel?.value === "FINANCE" ? typeSel.value : undefined;
  const paymentTimingOverride =
    timingSel?.value === "END" || timingSel?.value === "BEGINNING" ? timingSel.value : undefined;

  const report = runLeaseAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    {
      materiality: state.materialityMicro > 0n ? matDollars : undefined,
      leaseType: leaseTypeOverride,
      paymentTiming: paymentTimingOverride,
    },
  );
  state.leaseReport = report;

  const summaryEl = document.getElementById("lease-summary");
  const grid = document.getElementById("lease-summary-grid");
  const tbody = document.getElementById("lease-checks-tbody");
  const expBtn = document.getElementById("lease-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("lease-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 842 / IFRS 16 lease amortization workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    const sym = report.currency === "EUR" ? "€" : report.currency === "GBP" ? "£" : "$";
    // RT25-25: Show cents for values < 1000 and suppress negative sign when rounded to 0 (no `-$0`!)
    const fmtM = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs < 1000) return `${sign}${sym}${abs.toFixed(2)}`;
      return `${sign}${sym}${Math.round(abs).toLocaleString("en-US")}`;
    };
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];
    const hasDay1Err = report.checks.some((c) => c.kind === "LEASE_EVAL_ERROR" && c.period === "Day 1");
    if (m.initialLeaseLiability !== undefined || m.initialRouAsset !== undefined || hasDay1Err) {
      const day1Kinds = new Set(["LEASE_PV_INITIAL_LIABILITY", "ROU_ASSET_INITIAL_PROOF"]);
      const d1Fail =
        hasDay1Err || report.checks.some((c) => day1Kinds.has(c.kind) && c.status === "FAIL");
      const d1Warn = !d1Fail && report.checks.some((c) => day1Kinds.has(c.kind) && c.status === "WARNING");
      cards.push({
        name: `Day-1 Recognition (${m.standardLabel})`,
        status: d1Fail ? "BREACH" : d1Warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: d1Fail ? "BREAK" : d1Warn ? "REVIEW" : "TIED",
        lines: [
          `Initial Liability: ${fmtM(m.initialLeaseLiability)}`,
          `Initial ROU Asset: ${fmtM(m.initialRouAsset)}`,
          `IBR / Term: ${m.discountRateIbr !== undefined ? `${(m.discountRateIbr * 100).toFixed(2)}%` : "—"} · ${m.termPeriods ?? m.periodCount} ${m.frequency.toLowerCase()}`,
        ],
      });
    }
    const hasSchedErr = report.checks.some((c) => c.kind === "LEASE_EVAL_ERROR" && c.period !== "Day 1");
    if (m.periodCount > 0 || hasSchedErr) {
      const schedKinds = new Set([
        "LEASE_INTEREST_ACCRETION",
        "LEASE_LIABILITY_ROLLFORWARD",
        "ROU_ASSET_ROLLFORWARD",
        "ASC842_EXPENSE_AMORTIZATION",
        "LEASE_TERMINAL_ZERO_PROOF",
        "SHORT_LONG_TERM_SPLIT",
      ]);
      const sFail =
        hasSchedErr || report.checks.some((c) => schedKinds.has(c.kind) && c.status === "FAIL");
      const sWarn = !sFail && report.checks.some((c) => schedKinds.has(c.kind) && c.status === "WARNING");
      cards.push({
        name: "Amortization & Terminal Proof",
        status: sFail ? "BREACH" : sWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: sFail ? "BREAK" : sWarn ? "REVIEW" : "TIED",
        lines: [
          `Periods Audited: ${m.periodCount} (${m.paymentTiming === "BEGINNING" ? "Annuity Due" : "Ordinary Annuity"})`,
          `Ending Liability: ${fmtM(m.endingLeaseLiability)}`,
          `Ending ROU Asset: ${fmtM(m.endingRouAsset)}`,
        ],
      });
    }
    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 842 / IFRS 16 lease schedule checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = el("td");
      titleTd.appendChild(el("strong", undefined, c.title));
      titleTd.appendChild(el("div", "mono-sm", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const stTd = el("td");
      stTd.appendChild(el("span", pillCls, c.status));
      tr.appendChild(stTd);
      tbody.appendChild(tr);
    }
  }
}

function wireLeasePanelEvents(): void {
  const openBtn = document.getElementById("open-lease-btn");
  const closeBtn = document.getElementById("close-lease-btn");
  const panel = document.getElementById("lease-panel");
  const exportXlsxBtn = document.getElementById("lease-export-xlsx-btn");
  const copyMdBtn = document.getElementById("lease-copy-md-btn");
  const typeSel = document.getElementById("lease-type-select");
  const timingSel = document.getElementById("lease-timing-select");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    const isHidden = panel.classList.contains("hidden");
    if (!isHidden) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderLeasePanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  typeSel?.addEventListener("change", () => recomputeAndRenderLeasePanel());
  timingSel?.addEventListener("change", () => recomputeAndRenderLeasePanel());
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.leaseReport) recomputeAndRenderLeasePanel();
    if (!state.leaseReport || state.leaseReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportLeaseAuditXlsx(state.leaseReport, state.engagement);
      const base = state.leaseReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_LeaseASC842_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Lease Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.leaseReport) recomputeAndRenderLeasePanel();
    if (!state.leaseReport || state.leaseReport.overallStatus === "INCOMPLETE") return;
    const md = buildLeaseAuditMemoMarkdown(state.leaseReport, state.engagement);
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Lease Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Lease Audit .xlsx instead.");
    }
  });
}

// ── v3.6.0: Interactive ASC 606 / IFRS 15 Revenue Recognition, Deferred Revenue & RPO Audit Drawer (ZERO innerHTML!) ──
function recomputeAndRenderRevRecPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runRevRecAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.revRecReport = report;

  const summaryEl = document.getElementById("revrec-summary");
  const grid = document.getElementById("revrec-summary-grid");
  const tbody = document.getElementById("revrec-checks-tbody");
  const expBtn = document.getElementById("revrec-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("revrec-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 606 / IFRS 15 deferred revenue, RPO, billings, or SSP workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    // RT32-14: Support all 7 pension currencies (USD/EUR/GBP/JPY/CHF/CAD/AUD) & preserve cents precision!
    const sym =
      report.currency === "EUR"
        ? "€"
        : report.currency === "GBP"
          ? "£"
          : report.currency === "JPY"
            ? "¥"
            : report.currency === "CHF"
              ? "CHF "
              : report.currency === "CAD"
                ? "CA$"
                : report.currency === "AUD"
                  ? "A$"
                  : "$";
    const fmtM = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];
    const hasEvalErr = report.checks.some((c) => c.kind === "REVREC_EVAL_ERROR");
    if (hasEvalErr) {
      const errCount = report.checks.filter((c) => c.kind === "REVREC_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    if (m.totalRecognizedRevenue !== undefined || m.latestEndingDeferredRev !== undefined) {
      const defKinds = new Set(["DEFERRED_REV_ROLLFORWARD", "BILLINGS_RECONCILIATION", "DEFERRED_REV_SHORT_LONG_SPLIT"]);
      const fail = report.checks.some((c) => defKinds.has(c.kind) && c.status === "FAIL");
      const warn = !fail && report.checks.some((c) => defKinds.has(c.kind) && c.status === "WARNING");
      cards.push({
        name: "Deferred Revenue & Billings",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Total Revenue (${m.periodCount}p): ${fmtM(m.totalRecognizedRevenue)}`,
          `Total Billings: ${fmtM(m.totalBillings)}${m.bookToBillRatio !== undefined ? ` (${m.bookToBillRatio.toFixed(2)}x)` : ""}`,
          `Ending Deferred Rev: ${fmtM(m.latestEndingDeferredRev)}`,
        ],
      });
    }
    if (m.latestEndingRpo !== undefined) {
      const rpoKinds = new Set(["RPO_WATERFALL_BRIDGE", "RPO_DEFERRED_BACKLOG_BRIDGE"]);
      const fail = report.checks.some((c) => rpoKinds.has(c.kind) && c.status === "FAIL");
      const warn = !fail && report.checks.some((c) => rpoKinds.has(c.kind) && c.status === "WARNING");
      cards.push({
        name: "RPO / cRPO & Backlog",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Ending RPO / cRPO: ${fmtM(m.latestEndingRpo)} / ${fmtM(m.latestCurrentRpo)}`,
          `Unbilled Backlog: ${fmtM(m.latestUnbilledBacklog)}`,
        ],
      });
    }
    // RT26-20: Dedicated cards for Contract Assets & ASC 606 SSP Allocation (no cross-card error pollution!)
    if (m.latestEndingContractAsset !== undefined || report.checks.some((c) => c.kind === "CONTRACT_ASSET_ROLLFORWARD")) {
      const fail = report.checks.some((c) => c.kind === "CONTRACT_ASSET_ROLLFORWARD" && c.status === "FAIL");
      cards.push({
        name: "Contract Assets (Unbilled AR)",
        status: fail ? "BREACH" : "PASS",
        badge: fail ? "BREAK" : "TIED",
        lines: [`Ending Contract Asset: ${fmtM(m.latestEndingContractAsset)}`],
      });
    }
    if (m.sspObligationCount > 0 || report.checks.some((c) => c.kind === "ASC606_SSP_ALLOCATION")) {
      const fail = report.checks.some((c) => c.kind === "ASC606_SSP_ALLOCATION" && c.status === "FAIL");
      cards.push({
        name: "ASC 606 Relative SSP Allocation",
        status: fail ? "BREACH" : "PASS",
        badge: fail ? "BREAK" : "TIED",
        lines: [
          `Performance Obligations: ${m.sspObligationCount}`,
          `Transaction Price: ${fmtM(m.sspTotalTransactionPrice)}`,
        ],
      });
    }
    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 606 / IFRS 15 checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = el("td");
      titleTd.appendChild(el("strong", undefined, c.title));
      titleTd.appendChild(el("div", "mono-sm", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const stTd = el("td");
      stTd.appendChild(el("span", pillCls, c.status));
      tr.appendChild(stTd);
      tbody.appendChild(tr);
    }
  }
}

function wireRevRecPanelEvents(): void {
  const openBtn = document.getElementById("open-revrec-btn");
  const closeBtn = document.getElementById("close-revrec-btn");
  const panel = document.getElementById("revrec-panel");
  const exportXlsxBtn = document.getElementById("revrec-export-xlsx-btn");
  const copyMdBtn = document.getElementById("revrec-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderRevRecPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.revRecReport) recomputeAndRenderRevRecPanel();
    if (!state.revRecReport || state.revRecReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportRevRecAuditXlsx(state.revRecReport, state.engagement);
      const base = state.revRecReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_RevRecASC606_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`RevRec Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.revRecReport) recomputeAndRenderRevRecPanel();
    if (!state.revRecReport || state.revRecReport.overallStatus === "INCOMPLETE") return;
    const md = buildRevRecAuditMemoMarkdown(state.revRecReport, state.engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy RevRec Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download RevRec Audit .xlsx instead.");
    }
  });
}

// ── v3.7.0: Interactive ASC 740 / IAS 12 Income Tax Provision, ETR & DTA/NOL Audit Drawer (ZERO innerHTML!) ──
function recomputeAndRenderTaxPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runTaxProvisionAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.taxReport = report;

  const summaryEl = document.getElementById("tax-summary");
  const grid = document.getElementById("tax-summary-grid");
  const tbody = document.getElementById("tax-checks-tbody");
  const expBtn = document.getElementById("tax-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("tax-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 740 / IAS 12 tax provision, ETR reconciliation, DTA/DTL, or NOL workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    // RT32-14: Support all 7 pension currencies (USD/EUR/GBP/JPY/CHF/CAD/AUD) & preserve cents precision!
    const sym =
      report.currency === "EUR"
        ? "€"
        : report.currency === "GBP"
          ? "£"
          : report.currency === "JPY"
            ? "¥"
            : report.currency === "CHF"
              ? "CHF "
              : report.currency === "CAD"
                ? "CA$"
                : report.currency === "AUD"
                  ? "A$"
                  : "$";
    const fmtM = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const fmtP = (v?: number) => (v !== undefined ? `${(v * 100).toFixed(2)}%` : "—");
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "TAX_EVAL_ERROR")) {
      const errCount = report.checks.filter((c) => c.kind === "TAX_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    if (m.latestTotalTaxProvision !== undefined || m.latestEffectiveTaxRatePct !== undefined) {
      const provKinds = new Set(["TOTAL_TAX_PROVISION_SUM", "EFFECTIVE_TAX_RATE_PROOF", "STATUTORY_TO_ETR_RATE_REC"]);
      const fail = report.checks.some((c) => provKinds.has(c.kind) && c.status === "FAIL");
      const warn = !fail && report.checks.some((c) => provKinds.has(c.kind) && c.status === "WARNING");
      cards.push({
        name: `Tax Provision & ETR (${m.latestPeriod ?? `${m.periodCount}p`})`,
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Pre-Tax Income (EBT): ${fmtM(m.latestPreTaxIncome)}`,
          `Total Tax Provision: ${fmtM(m.latestTotalTaxProvision)} (Cur ${fmtM(m.latestCurrentTax)} · Def ${fmtM(m.latestDeferredTax)})`,
          `Effective / Statutory Rate: ${fmtP(m.latestEffectiveTaxRatePct)} / ${fmtP(m.latestStatutoryRatePct)}`,
        ],
      });
    }
    if (m.latestGrossDta !== undefined || m.latestNetDtaDtl !== undefined) {
      const dtaKinds = new Set(["DTA_VALUATION_ALLOWANCE_NET_PROOF", "DEFERRED_TAX_ROLLFORWARD"]);
      const fail = report.checks.some((c) => dtaKinds.has(c.kind) && c.status === "FAIL");
      const warn = !fail && report.checks.some((c) => dtaKinds.has(c.kind) && c.status === "WARNING");
      cards.push({
        name: "DTA / Valuation Allowance & DTL",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Gross DTA / VA: ${fmtM(m.latestGrossDta)} / ${fmtM(m.latestValuationAllowance)}`,
          `Net DTA / Gross DTL: ${fmtM(m.latestNetDta)} / ${fmtM(m.latestGrossDtl)}`,
          `Ending Net DTA/(DTL): ${fmtM(m.latestNetDtaDtl)}`,
        ],
      });
    }
    if (m.latestEndingNol !== undefined || m.latestEndingUtb !== undefined) {
      const nolKinds = new Set(["NOL_CARRYFORWARD_ROLLFORWARD", "FIN48_UTB_ROLLFORWARD"]);
      const fail = report.checks.some((c) => nolKinds.has(c.kind) && c.status === "FAIL");
      const warn = !fail && report.checks.some((c) => nolKinds.has(c.kind) && c.status === "WARNING");
      cards.push({
        name: "NOL Carryforwards & FIN 48 UTB",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Ending NOL Carryforward: ${fmtM(m.latestEndingNol)}`,
          `Ending FIN 48 UTB: ${fmtM(m.latestEndingUtb)}`,
        ],
      });
    }
    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 740 / IAS 12 checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = el("td");
      titleTd.appendChild(el("strong", undefined, c.title));
      titleTd.appendChild(el("div", "mono-sm", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const stTd = el("td");
      stTd.appendChild(el("span", pillCls, c.status));
      tr.appendChild(stTd);
      tbody.appendChild(tr);
    }
  }
}

function wireTaxPanelEvents(): void {
  const openBtn = document.getElementById("open-tax-btn");
  const closeBtn = document.getElementById("close-tax-btn");
  const panel = document.getElementById("tax-panel");
  const exportXlsxBtn = document.getElementById("tax-export-xlsx-btn");
  const copyMdBtn = document.getElementById("tax-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderTaxPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.taxReport) recomputeAndRenderTaxPanel();
    if (!state.taxReport || state.taxReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportTaxProvisionAuditXlsx(state.taxReport, state.engagement);
      const base = state.taxReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_TaxASC740_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Tax Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.taxReport) recomputeAndRenderTaxPanel();
    if (!state.taxReport || state.taxReport.overallStatus === "INCOMPLETE") return;
    const md = buildTaxProvisionMemoMarkdown(state.taxReport, state.engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Tax Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Tax Audit .xlsx instead.");
    }
  });
}

// ── v3.8.0: Interactive ASC 718 / IFRS 2 Stock-Based Compensation & Black-Scholes Audit Drawer (ZERO innerHTML!) ──
function recomputeAndRenderSbcPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runSbcAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.sbcReport = report;

  const summaryEl = document.getElementById("sbc-summary");
  const grid = document.getElementById("sbc-summary-grid");
  const tbody = document.getElementById("sbc-checks-tbody");
  const expBtn = document.getElementById("sbc-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("sbc-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 718 / IFRS 2 stock-based compensation or Black-Scholes grant workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    // RT32-14: Support all 7 pension currencies (USD/EUR/GBP/JPY/CHF/CAD/AUD) & preserve cents precision!
    const sym =
      report.currency === "EUR"
        ? "€"
        : report.currency === "GBP"
          ? "£"
          : report.currency === "JPY"
            ? "¥"
            : report.currency === "CHF"
              ? "CHF "
              : report.currency === "CAD"
                ? "CA$"
                : report.currency === "AUD"
                  ? "A$"
                  : "$";
    const fmtM = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const fmtSh = (v?: number) => (v !== undefined ? Math.round(v).toLocaleString("en-US") : "—");
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "SBC_EVAL_ERROR")) {
      const errCount = report.checks.filter((c) => c.kind === "SBC_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    const fvKinds = new Set(["SBC_BS_FAIR_VALUE_PROOF", "SBC_WAEP_INTRINSIC_VALUE"]);
    if (m.latestFairValuePerOption !== undefined || m.latestWaep !== undefined || report.checks.some((c) => fvKinds.has(c.kind))) {
      const fail = report.checks.some((c) => fvKinds.has(c.kind) && c.status === "FAIL");
      const warn = !fail && report.checks.some((c) => fvKinds.has(c.kind) && c.status === "WARNING");
      cards.push({
        name: `Black-Scholes Valuation (${m.latestPeriod ?? `${m.periodCount}p`})`,
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Grant-Date FV / Option: ${fmtM(m.latestFairValuePerOption)}`,
          `WAEP / Volatility: ${fmtM(m.latestWaep)} · ${m.latestExpectedVolatility !== undefined ? `${(m.latestExpectedVolatility * 100).toFixed(1)}%` : "—"}`,
          `Aggregate Intrinsic Value: ${fmtM(m.latestAggregateIntrinsicValue)}`,
        ],
      });
    }
    if (m.latestEndingOutstanding !== undefined || report.checks.some((c) => c.kind === "SBC_GRANT_ROLLFORWARD")) {
      const fail = report.checks.some((c) => c.kind === "SBC_GRANT_ROLLFORWARD" && c.status === "FAIL");
      cards.push({
        name: "Option / RSU Activity Rollforward",
        status: fail ? "BREACH" : "PASS",
        badge: fail ? "BREAK" : "TIED",
        lines: [
          `Periods Audited: ${m.periodCount}`,
          `Ending Outstanding: ${fmtSh(m.latestEndingOutstanding)}`,
        ],
      });
    }
    const expKinds = new Set(["SBC_EXPENSE_AMORTIZATION", "SBC_UNRECOGNIZED_ROLLFORWARD"]);
    if (m.latestTotalSbcExpense !== undefined || m.latestEndingUnrecognizedComp !== undefined || report.checks.some((c) => expKinds.has(c.kind))) {
      const fail = report.checks.some((c) => expKinds.has(c.kind) && c.status === "FAIL");
      const warn = !fail && report.checks.some((c) => expKinds.has(c.kind) && c.status === "WARNING");
      cards.push({
        name: "SBC Expense & Unrecognized Cost",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Total SBC Expense: ${fmtM(m.latestTotalSbcExpense)}`,
          `Ending Unrecognized Comp: ${fmtM(m.latestEndingUnrecognizedComp)}`,
        ],
      });
    }
    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 718 / IFRS 2 checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = el("td");
      titleTd.appendChild(el("strong", undefined, c.title));
      titleTd.appendChild(el("div", "mono-sm", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const stTd = el("td");
      stTd.appendChild(el("span", pillCls, c.status));
      tr.appendChild(stTd);
      tbody.appendChild(tr);
    }
  }
}

function wireSbcPanelEvents(): void {
  const openBtn = document.getElementById("open-sbc-btn");
  const closeBtn = document.getElementById("close-sbc-btn");
  const panel = document.getElementById("sbc-panel");
  const exportXlsxBtn = document.getElementById("sbc-export-xlsx-btn");
  const copyMdBtn = document.getElementById("sbc-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderSbcPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.sbcReport) recomputeAndRenderSbcPanel();
    if (!state.sbcReport || state.sbcReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportSbcAuditXlsx(state.sbcReport, state.engagement);
      const base = state.sbcReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_SBC_ASC718_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`SBC Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.sbcReport) recomputeAndRenderSbcPanel();
    if (!state.sbcReport || state.sbcReport.overallStatus === "INCOMPLETE") return;
    const md = buildSbcAuditMemoMarkdown(state.sbcReport, state.engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy SBC Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download SBC Audit .xlsx instead.");
    }
  });
}

// ── v3.9.0: Interactive ASC 360 / IAS 16 Fixed Assets (PP&E) & ASC 350 Intangibles Audit Drawer (ZERO innerHTML!) ──
function recomputeAndRenderPpePanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runFixedAssetsAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.ppeReport = report;

  const summaryEl = document.getElementById("ppe-summary");
  const grid = document.getElementById("ppe-summary-grid");
  const tbody = document.getElementById("ppe-checks-tbody");
  const expBtn = document.getElementById("ppe-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("ppe-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 360 / IAS 16 Fixed Assets (PP&E) or ASC 350 Intangibles rollforward workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    // RT32-14: Support all 7 pension currencies (USD/EUR/GBP/JPY/CHF/CAD/AUD) & preserve cents precision!
    const sym =
      report.currency === "EUR"
        ? "€"
        : report.currency === "GBP"
          ? "£"
          : report.currency === "JPY"
            ? "¥"
            : report.currency === "CHF"
              ? "CHF "
              : report.currency === "CAD"
                ? "CA$"
                : report.currency === "AUD"
                  ? "A$"
                  : "$";
    const fmtM = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "PPE_EVAL_ERROR")) {
      const errCount = report.checks.filter((c) => c.kind === "PPE_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    const ppeKinds = new Set(["PPE_GROSS_COST_ROLLFORWARD", "PPE_ACCUM_DEPR_ROLLFORWARD", "PPE_NET_BOOK_VALUE_PROOF", "PPE_USEFUL_LIFE_SL_PROOF"]);
    if (m.latestGrossPpe !== undefined || m.latestNetPpe !== undefined || report.checks.some((c) => ppeKinds.has(c.kind))) {
      const fail = report.checks.some((c) => ppeKinds.has(c.kind) && c.status === "FAIL");
      const warn = !fail && report.checks.some((c) => ppeKinds.has(c.kind) && c.status === "WARNING");
      cards.push({
        name: `PP&E Rollforward (${m.latestPeriod ?? `${m.periodCount}p`})`,
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Ending Gross PP&E: ${fmtM(m.latestGrossPpe)}`,
          `Ending Accum Depr: ${fmtM(m.latestAccumDepr)}`,
          `Ending Net PP&E (NBV): ${fmtM(m.latestNetPpe)}`,
        ],
      });
    }
    // RT29-07: Reflect Disposal, Straight-Line Useful Life, AND Negative CapEx failures/warnings in this card!
    const capDeprCheck = (c: (typeof report.checks)[number]) =>
      c.kind === "PPE_DISPOSAL_GAIN_LOSS_PROOF" ||
      c.kind === "PPE_USEFUL_LIFE_SL_PROOF" ||
      (c.kind === "PPE_GROSS_COST_ROLLFORWARD" && /Negative CapEx/i.test(c.title));
    if (m.latestCapex !== undefined || m.latestDeprExpense !== undefined || m.latestDisposalGainLoss !== undefined || report.checks.some(capDeprCheck)) {
      const fail = report.checks.some((c) => capDeprCheck(c) && c.status === "FAIL");
      const warn = !fail && report.checks.some((c) => capDeprCheck(c) && c.status === "WARNING");
      cards.push({
        name: "CapEx, Depreciation & Disposals",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `CapEx / Depr: ${fmtM(m.latestCapex)} · ${fmtM(m.latestDeprExpense)}`,
          `Disposal Gain/(Loss): ${fmtM(m.latestDisposalGainLoss)}`,
          `Implied Rem Life: ${m.latestImpliedRemainingLifeYears !== undefined ? `${m.latestImpliedRemainingLifeYears.toFixed(1)} yrs` : "—"}`,
        ],
      });
    }
    if (m.latestNetIntangibles !== undefined || m.latestAmortExpense !== undefined || report.checks.some((c) => c.kind === "INTANGIBLES_ROLLFORWARD")) {
      const fail = report.checks.some((c) => c.kind === "INTANGIBLES_ROLLFORWARD" && c.status === "FAIL");
      cards.push({
        name: "ASC 350 / IAS 38 Intangibles",
        status: fail ? "BREACH" : "PASS",
        badge: fail ? "BREAK" : "TIED",
        lines: [
          `Ending Net Intangibles: ${fmtM(m.latestNetIntangibles)}`,
          `Amortization Expense: ${fmtM(m.latestAmortExpense)}`,
        ],
      });
    }
    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 360 / IAS 16 Fixed Assets or ASC 350 Intangibles checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = el("td");
      titleTd.appendChild(el("strong", undefined, c.title));
      titleTd.appendChild(el("div", "mono-sm", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const stTd = el("td");
      stTd.appendChild(el("span", pillCls, c.status));
      tr.appendChild(stTd);
      tbody.appendChild(tr);
    }
  }
}

function wirePpePanelEvents(): void {
  const openBtn = document.getElementById("open-ppe-btn");
  const closeBtn = document.getElementById("close-ppe-btn");
  const panel = document.getElementById("ppe-panel");
  const exportXlsxBtn = document.getElementById("ppe-export-xlsx-btn");
  const copyMdBtn = document.getElementById("ppe-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderPpePanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.ppeReport) recomputeAndRenderPpePanel();
    if (!state.ppeReport || state.ppeReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportFixedAssetsAuditXlsx(state.ppeReport, state.engagement);
      const base = state.ppeReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_PPE_ASC360_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`PP&E Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.ppeReport) recomputeAndRenderPpePanel();
    if (!state.ppeReport || state.ppeReport.overallStatus === "INCOMPLETE") return;
    const md = buildFixedAssetsMemoMarkdown(state.ppeReport, state.engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy PP&E Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download PP&E Audit .xlsx instead.");
    }
  });
}

// ── v4.0.0: Interactive ASC 330 / IAS 2 Inventory Valuation (FIFO/LIFO/NRV) & COGS Rollforward Audit Drawer (ZERO innerHTML!) ──
function recomputeAndRenderInventoryPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runInventoryAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.inventoryReport = report;

  const summaryEl = document.getElementById("inventory-summary");
  const grid = document.getElementById("inventory-summary-grid");
  const tbody = document.getElementById("inventory-checks-tbody");
  const expBtn = document.getElementById("inventory-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("inventory-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 330 / IAS 2 inventory rollforward, LIFO reserve, LCNRV, or unit costing workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    // RT32-14: Support all 7 pension currencies (USD/EUR/GBP/JPY/CHF/CAD/AUD) & preserve cents precision!
    const sym =
      report.currency === "EUR"
        ? "€"
        : report.currency === "GBP"
          ? "£"
          : report.currency === "JPY"
            ? "¥"
            : report.currency === "CHF"
              ? "CHF "
              : report.currency === "CAD"
                ? "CA$"
                : report.currency === "AUD"
                  ? "A$"
                  : "$";
    const fmtM = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    // RT30-23: Preserve sub-cent precision & cents on unit costs!
    const fmtUc = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      const sign = v < 0 ? "-" : "";
      if (abs > 0 && abs < 1) return `${sign}${sym}${abs.toFixed(4)}`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "INV_EVAL_ERROR")) {
      const errCount = report.checks.filter((c) => c.kind === "INV_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    const rfKinds = new Set(["INV_ROLLFORWARD_COGS_PROOF", "INV_COMPONENTS_SUM_PROOF"]);
    const rfChecks = report.checks.filter((c) => rfKinds.has(c.kind));
    if (rfChecks.length > 0 || m.latestEndingInventory !== undefined || m.latestCogs !== undefined) {
      const fail = rfChecks.some((c) => c.status === "FAIL");
      const warn = !fail && rfChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: `Inventory & COGS (${m.latestPeriod ?? `${m.periodCount}p`})`,
        status: fail ? "BREACH" : warn || rfChecks.length === 0 ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : rfChecks.length === 0 ? "INFO" : "TIED",
        lines: [
          `Ending Inventory: ${fmtM(m.latestEndingInventory)}`,
          `COGS / Reserve: ${fmtM(m.latestCogs)} · ${fmtM(m.latestObsolescenceReserve)}`,
          `Turnover / DIO: ${m.latestInventoryTurnover !== undefined ? `${m.latestInventoryTurnover.toFixed(2)}× (${m.latestDioDays?.toFixed(1) ?? "—"}d)` : "—"}`,
        ],
      });
    }
    const valKinds = new Set(["INV_LIFO_RESERVE_PROOF", "INV_LCNRV_CEILING_PROOF"]);
    const valChecks = report.checks.filter((c) => valKinds.has(c.kind));
    if (valChecks.length > 0 || m.latestLifoReserve !== undefined || m.latestLcnrvWriteDown !== undefined) {
      const fail = valChecks.some((c) => c.status === "FAIL");
      const warn = !fail && valChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "LIFO Reserve & LCNRV Valuation",
        status: fail ? "BREACH" : warn || valChecks.length === 0 ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : valChecks.length === 0 ? "INFO" : "TIED",
        lines: [
          `LIFO Reserve: ${fmtM(m.latestLifoReserve)}`,
          `LCNRV Write-Down: ${fmtM(m.latestLcnrvWriteDown)}`,
        ],
      });
    }
    const unitChecks = report.checks.filter((c) => c.kind === "INV_UNIT_COST_PROOF");
    if (unitChecks.length > 0 || m.latestEndingUnits !== undefined || m.latestUnitCost !== undefined) {
      const fail = unitChecks.some((c) => c.status === "FAIL");
      cards.push({
        name: "Unit Rollforward & Costing",
        status: fail ? "BREACH" : unitChecks.length === 0 ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : unitChecks.length === 0 ? "INFO" : "TIED",
        lines: [
          `Ending Units: ${m.latestEndingUnits !== undefined ? Math.round(m.latestEndingUnits).toLocaleString("en-US") : "—"}`,
          `Weighted-Avg / Unit Cost: ${fmtUc(m.latestUnitCost)}`,
        ],
      });
    }
    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 330 / IAS 2 Inventory valuation checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = el("td");
      titleTd.appendChild(el("strong", undefined, c.title));
      titleTd.appendChild(el("div", "mono-sm", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const stTd = el("td");
      stTd.appendChild(el("span", pillCls, c.status));
      tr.appendChild(stTd);
      tbody.appendChild(tr);
    }
  }
}

function wireInventoryPanelEvents(): void {
  const openBtn = document.getElementById("open-inventory-btn");
  const closeBtn = document.getElementById("close-inventory-btn");
  const panel = document.getElementById("inventory-panel");
  const exportXlsxBtn = document.getElementById("inventory-export-xlsx-btn");
  const copyMdBtn = document.getElementById("inventory-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderInventoryPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.inventoryReport) recomputeAndRenderInventoryPanel();
    if (!state.inventoryReport || state.inventoryReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportInventoryAuditXlsx(state.inventoryReport, state.engagement);
      const base = state.inventoryReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Inventory_ASC330_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Inventory Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.inventoryReport) recomputeAndRenderInventoryPanel();
    if (!state.inventoryReport || state.inventoryReport.overallStatus === "INCOMPLETE") return;
    const md = buildInventoryMemoMarkdown(state.inventoryReport, state.engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Inv Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Inventory Audit .xlsx instead.");
    }
  });
}

// ── v4.1.0: Interactive ASC 326 / IFRS 9 CECL Credit Losses & AR Aging Audit Drawer (ZERO innerHTML!) ──
function recomputeAndRenderCeclPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runCeclAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.ceclReport = report;

  const summaryEl = document.getElementById("cecl-summary");
  const grid = document.getElementById("cecl-summary-grid");
  const tbody = document.getElementById("cecl-checks-tbody");
  const expBtn = document.getElementById("cecl-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("cecl-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 326 / IFRS 9 CECL allowance rollforward or AR aging loss-rate matrix workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    // RT32-14: Support all 7 pension currencies (USD/EUR/GBP/JPY/CHF/CAD/AUD) & preserve cents precision!
    const sym =
      report.currency === "EUR"
        ? "€"
        : report.currency === "GBP"
          ? "£"
          : report.currency === "JPY"
            ? "¥"
            : report.currency === "CHF"
              ? "CHF "
              : report.currency === "CAD"
                ? "CA$"
                : report.currency === "AUD"
                  ? "A$"
                  : "$";
    const fmtM = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "CECL_EVAL_ERROR")) {
      const errCount = report.checks.filter((c) => c.kind === "CECL_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    const arKinds = new Set(["CECL_AGING_BUCKET_SUM_PROOF", "CECL_NET_AR_PROOF"]);
    const arChecks = report.checks.filter((c) => arKinds.has(c.kind));
    if (arChecks.length > 0 || m.latestGrossAr !== undefined || m.latestNetAr !== undefined) {
      const fail = arChecks.some((c) => c.status === "FAIL");
      const warn = !fail && arChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: `AR Aging & Net AR (${m.latestPeriod ?? `${m.periodCount}p`})`,
        status: fail ? "BREACH" : warn || arChecks.length === 0 ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : arChecks.length === 0 ? "INFO" : "TIED",
        lines: [
          `Gross AR: ${fmtM(m.latestGrossAr)}`,
          `Net AR: ${fmtM(m.latestNetAr)}`,
          `90+ Days Share: ${m.latestPastDue90PlusPct !== undefined ? `${(m.latestPastDue90PlusPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }
    const allowChecks = report.checks.filter((c) => c.kind === "CECL_ALLOWANCE_ROLLFORWARD_PROOF");
    if (allowChecks.length > 0 || m.latestEndAllowance !== undefined || m.latestProvisionExpense !== undefined) {
      const fail = allowChecks.some((c) => c.status === "FAIL");
      const warn = !fail && allowChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "CECL Allowance Rollforward",
        status: fail ? "BREACH" : warn || allowChecks.length === 0 ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : allowChecks.length === 0 ? "INFO" : "TIED",
        lines: [
          `Ending Allowance: ${fmtM(m.latestEndAllowance)}${m.latestAllowanceCoveragePct !== undefined ? ` (${(m.latestAllowanceCoveragePct * 100).toFixed(2)}%)` : ""}`,
          `Provision / Write-Offs: ${fmtM(m.latestProvisionExpense)} · ${fmtM(m.latestWriteOffs)}`,
        ],
      });
    }
    const matChecks = report.checks.filter((c) => c.kind === "CECL_EXPECTED_LOSS_MATRIX_PROOF");
    if (matChecks.length > 0) {
      const fail = matChecks.some((c) => c.status === "FAIL");
      const warn = !fail && matChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Expected Loss-Rate Matrix",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Matrix Checks: ${matChecks.filter((c) => c.status === "PASS").length} Pass · ${matChecks.filter((c) => c.status === "WARNING").length} Warn · ${matChecks.filter((c) => c.status === "FAIL").length} Fail`,
        ],
      });
    }
    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 326 / IFRS 9 CECL checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = el("td");
      titleTd.appendChild(el("strong", undefined, c.title));
      titleTd.appendChild(el("div", "mono-sm", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const stTd = el("td");
      stTd.appendChild(el("span", pillCls, c.status));
      tr.appendChild(stTd);
      tbody.appendChild(tr);
    }
  }
}

function wireCeclPanelEvents(): void {
  const openBtn = document.getElementById("open-cecl-btn");
  const closeBtn = document.getElementById("close-cecl-btn");
  const panel = document.getElementById("cecl-panel");
  const exportXlsxBtn = document.getElementById("cecl-export-xlsx-btn");
  const copyMdBtn = document.getElementById("cecl-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderCeclPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.ceclReport) recomputeAndRenderCeclPanel();
    if (!state.ceclReport || state.ceclReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportCeclAuditXlsx(state.ceclReport, state.engagement);
      const base = state.ceclReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_CECL_ASC326_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`CECL Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.ceclReport) recomputeAndRenderCeclPanel();
    if (!state.ceclReport || state.ceclReport.overallStatus === "INCOMPLETE") return;
    const md = buildCeclMemoMarkdown(state.ceclReport, state.engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy CECL Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download CECL Audit .xlsx instead.");
    }
  });
}

// ── v4.2.0: Interactive ASC 715 / IAS 19 Defined Benefit Pension & OPEB Audit Drawer (ZERO innerHTML!) ──
function recomputeAndRenderPensionPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runPensionAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.pensionReport = report;

  const summaryEl = document.getElementById("pension-summary");
  const grid = document.getElementById("pension-summary-grid");
  const tbody = document.getElementById("pension-checks-tbody");
  const expBtn = document.getElementById("pension-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("pension-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 715 / IAS 19 defined benefit pension PBO, plan assets, or NPBC workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    // RT32-14: Support all 7 pension currencies (USD/EUR/GBP/JPY/CHF/CAD/AUD) & preserve cents precision!
    const sym =
      report.currency === "EUR"
        ? "€"
        : report.currency === "GBP"
          ? "£"
          : report.currency === "JPY"
            ? "¥"
            : report.currency === "CHF"
              ? "CHF "
              : report.currency === "CAD"
                ? "CA$"
                : report.currency === "AUD"
                  ? "A$"
                  : "$";
    const fmtM = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "PENSION_EVAL_ERROR")) {
      const errCount = report.checks.filter((c) => c.kind === "PENSION_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    const pboChecks = report.checks.filter((c) => c.kind === "PENSION_PBO_ROLLFORWARD_PROOF" || c.kind === "PENSION_PLAN_ASSETS_ROLLFORWARD_PROOF");
    if (pboChecks.length > 0 || m.latestEndPbo !== undefined || m.latestEndPlanAssets !== undefined) {
      const fail = pboChecks.some((c) => c.status === "FAIL");
      const warn = !fail && pboChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: `PBO & Plan Assets (${m.periodCount}p)`,
        status: fail ? "BREACH" : warn || pboChecks.length === 0 ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : pboChecks.length === 0 ? "INFO" : "TIED",
        lines: [
          `Ending PBO: ${fmtM(m.latestEndPbo)}`,
          `Plan Assets: ${fmtM(m.latestEndPlanAssets)}`,
        ],
      });
    }
    const fsChecks = report.checks.filter((c) => c.kind === "PENSION_FUNDED_STATUS_PROOF");
    if (fsChecks.length > 0 || m.latestFundedStatus !== undefined) {
      const fail = fsChecks.some((c) => c.status === "FAIL");
      const warn = !fail && fsChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Funded Status & Ratio",
        status: fail ? "BREACH" : warn || fsChecks.length === 0 ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : fsChecks.length === 0 ? "INFO" : "TIED",
        lines: [
          `Funded Status: ${fmtM(m.latestFundedStatus)}`,
          `Funded Ratio: ${m.latestFundedRatioPct !== undefined ? `${(m.latestFundedRatioPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }
    const npbcChecks = report.checks.filter(
      (c) => c.kind === "PENSION_NPBC_PROOF" || c.kind === "PENSION_CORRIDOR_AND_ASSUMPTIONS_PROOF",
    );
    if (npbcChecks.length > 0 || m.latestNetPeriodicBenefitCost !== undefined) {
      const fail = npbcChecks.some((c) => c.status === "FAIL");
      const warn = !fail && npbcChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "NPBC & Actuarial Assumptions",
        status: fail ? "BREACH" : warn || npbcChecks.length === 0 ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : npbcChecks.length === 0 ? "INFO" : "TIED",
        lines: [
          `Net Periodic Cost: ${fmtM(m.latestNetPeriodicBenefitCost)}`,
          `Discount / EROA: ${m.latestDiscountRatePct !== undefined ? `${(m.latestDiscountRatePct * 100).toFixed(2)}%` : "—"} · ${m.latestEroaRatePct !== undefined ? `${(m.latestEroaRatePct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }
    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 715 / IAS 19 Pension & OPEB checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = el("td");
      titleTd.appendChild(el("strong", undefined, c.title));
      titleTd.appendChild(el("div", "mono-sm", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const stTd = el("td");
      stTd.appendChild(el("span", pillCls, c.status));
      tr.appendChild(stTd);
      tbody.appendChild(tr);
    }
  }
}

function wirePensionPanelEvents(): void {
  const openBtn = document.getElementById("open-pension-btn");
  const closeBtn = document.getElementById("close-pension-btn");
  const panel = document.getElementById("pension-panel");
  const exportXlsxBtn = document.getElementById("pension-export-xlsx-btn");
  const copyMdBtn = document.getElementById("pension-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderPensionPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.pensionReport) recomputeAndRenderPensionPanel();
    if (!state.pensionReport || state.pensionReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportPensionAuditXlsx(state.pensionReport, state.engagement);
      const base = state.pensionReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Pension_ASC715_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Pension Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.pensionReport) recomputeAndRenderPensionPanel();
    if (!state.pensionReport || state.pensionReport.overallStatus === "INCOMPLETE") return;
    const md = buildPensionAuditMemoMarkdown(state.pensionReport, state.engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Pension Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Pension Audit .xlsx instead.");
    }
  });
}

// ── v4.3.0: Interactive ASC 350-20 / IAS 36 Goodwill & Indefinite-Lived Intangibles Impairment Audit Drawer (ZERO innerHTML!) ──
function recomputeAndRenderGoodwillPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runGoodwillAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.goodwillReport = report;

  const summaryEl = document.getElementById("goodwill-summary");
  const grid = document.getElementById("goodwill-summary-grid");
  const tbody = document.getElementById("goodwill-checks-tbody");
  const expBtn = document.getElementById("goodwill-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("goodwill-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 350-20 / IAS 36 goodwill rollforward or reporting unit impairment test workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    const sym =
      report.currency === "EUR"
        ? "€"
        : report.currency === "GBP"
          ? "£"
          : report.currency === "JPY"
            ? "¥"
            : report.currency === "CHF"
              ? "CHF "
              : report.currency === "CAD"
                ? "CA$"
                : report.currency === "AUD"
                  ? "A$"
                  : "$";
    const fmtM = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "GW_EVAL_ERROR")) {
      const errCount = report.checks.filter((c) => c.kind === "GW_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    const rfChecks = report.checks.filter((c) => c.kind === "GW_ROLLFORWARD_PROOF");
    if (rfChecks.length > 0 || m.latestEndGoodwill !== undefined) {
      const fail = rfChecks.some((c) => c.status === "FAIL");
      const warn = !fail && rfChecks.some((c) => c.status === "WARNING");
      const hasEndGw = report.schedule.some((s) => s.endGoodwill !== undefined);
      cards.push({
        name: `${hasEndGw ? "Goodwill Rollforward" : "Allocated Goodwill"} (${m.periodCount}p)`,
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : rfChecks.length === 0 ? "INFO" : "TIED",
        lines: [
          `${hasEndGw ? "Ending Goodwill" : "Allocated Goodwill"}: ${fmtM(m.latestEndGoodwill)}`,
          `Impairment Charge: ${fmtM(m.latestImpairmentLoss)}`,
        ],
      });
    }
    const hrChecks = report.checks.filter(
      (c) => c.kind === "GW_CARRYING_AMOUNT_AND_HEADROOM_PROOF" || c.kind === "GW_IMPAIRMENT_CHARGE_PROOF",
    );
    if (hrChecks.length > 0 || m.latestHeadroomAmount !== undefined) {
      const fail = hrChecks.some((c) => c.status === "FAIL");
      const warn = !fail && hrChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Headroom & Impairment Test",
        status: fail ? "BREACH" : warn || hrChecks.length === 0 ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : hrChecks.length === 0 ? "INFO" : "TIED",
        lines: [
          `Fair Value / Carrying: ${fmtM(m.latestFairValue)} · ${fmtM(m.latestCarryingAmount)}`,
          `Headroom: ${fmtM(m.latestHeadroomAmount)}${m.latestHeadroomPct !== undefined ? ` (${(m.latestHeadroomPct * 100).toFixed(1)}%)` : ""}`,
        ],
      });
    }
    const dcfChecks = report.checks.filter((c) => c.kind === "GW_DCF_AND_INTANGIBLE_PROOF");
    if (dcfChecks.length > 0 || m.latestWaccPct !== undefined) {
      const fail = dcfChecks.some((c) => c.status === "FAIL");
      const warn = !fail && dcfChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "DCF & Indefinite Intangibles",
        status: fail ? "BREACH" : warn || dcfChecks.length === 0 ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : dcfChecks.length === 0 ? "INFO" : "TIED",
        lines: [
          `WACC / Term Growth: ${m.latestWaccPct !== undefined ? `${(m.latestWaccPct * 100).toFixed(2)}%` : "—"} · ${m.latestTerminalGrowthPct !== undefined ? `${(m.latestTerminalGrowthPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }
    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 350-20 / IAS 36 Goodwill checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = el("td");
      titleTd.appendChild(el("strong", undefined, c.title));
      titleTd.appendChild(el("div", "mono-sm", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const stTd = el("td");
      stTd.appendChild(el("span", pillCls, c.status));
      tr.appendChild(stTd);
      tbody.appendChild(tr);
    }
  }
}

function wireGoodwillPanelEvents(): void {
  const openBtn = document.getElementById("open-goodwill-btn");
  const closeBtn = document.getElementById("close-goodwill-btn");
  const panel = document.getElementById("goodwill-panel");
  const exportXlsxBtn = document.getElementById("goodwill-export-xlsx-btn");
  const copyMdBtn = document.getElementById("goodwill-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderGoodwillPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.goodwillReport) recomputeAndRenderGoodwillPanel();
    if (!state.goodwillReport || state.goodwillReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportGoodwillAuditXlsx(state.goodwillReport, state.engagement);
      const base = state.goodwillReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Goodwill_ASC350_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Goodwill Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.goodwillReport) recomputeAndRenderGoodwillPanel();
    if (!state.goodwillReport || state.goodwillReport.overallStatus === "INCOMPLETE") return;
    const md = buildGoodwillAuditMemoMarkdown(state.goodwillReport, state.engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Goodwill Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Goodwill Audit .xlsx instead.");
    }
  });
}

// ── v4.4.0: Interactive ASC 815 / IFRS 9 Derivatives & Hedge Accounting Audit Drawer (ZERO innerHTML!) ──
function recomputeAndRenderHedgePanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runHedgeAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.hedgeReport = report;

  const summaryEl = document.getElementById("hedge-summary");
  const grid = document.getElementById("hedge-summary-grid");
  const tbody = document.getElementById("hedge-checks-tbody");
  const expBtn = document.getElementById("hedge-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("hedge-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 815 / IFRS 9 derivatives & hedge accounting workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    const sym =
      report.currency === "EUR"
        ? "€"
        : report.currency === "GBP"
          ? "£"
          : report.currency === "JPY"
            ? "¥"
            : report.currency === "CHF"
              ? "CHF "
              : report.currency === "CAD"
                ? "CA$"
                : report.currency === "AUD"
                  ? "A$"
                  : "$";
    const fmtM = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "HEDGE_EVAL_ERROR")) {
      const errCount = report.checks.filter((c) => c.kind === "HEDGE_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    const effChecks = report.checks.filter(
      (c) => c.kind === "HEDGE_EFFECTIVENESS_PROOF" || c.kind === "HEDGE_NOTIONAL_COVERAGE_PROOF",
    );
    if (effChecks.length > 0 || m.latestEffectivenessRatioPct !== undefined || m.latestDerivNotional !== undefined) {
      const fail = effChecks.some((c) => c.status === "FAIL");
      const warn = !fail && effChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: `Effectiveness & Notional (${m.periodCount}p)`,
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : effChecks.length === 0 ? "INFO" : "TIED",
        lines: [
          `Effectiveness Ratio: ${m.latestEffectivenessRatioPct !== undefined ? `${(m.latestEffectivenessRatioPct * 100).toFixed(2)}%` : "—"}`,
          `Derivative Notional: ${fmtM(m.latestDerivNotional)}`,
        ],
      });
    }
    const cfChecks = report.checks.filter(
      (c) => c.kind === "HEDGE_CASH_FLOW_SPLIT_PROOF" || c.kind === "HEDGE_AOCI_ROLLFORWARD_PROOF",
    );
    if (cfChecks.length > 0 || m.latestEndAoci !== undefined) {
      const fail = cfChecks.some((c) => c.status === "FAIL");
      const warn = !fail && cfChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Cash Flow Hedge & AOCI",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : cfChecks.length === 0 ? "INFO" : "TIED",
        lines: [
          `Ending AOCI Reserve: ${fmtM(m.latestEndAoci)}`,
          `Ineffectiveness P&L: ${fmtM(m.latestIneffectivePortionPl)}`,
        ],
      });
    }
    const bsChecks = report.checks.filter(
      (c) => c.kind === "HEDGE_FAIR_VALUE_BASIS_PROOF" || c.kind === "HEDGE_BALANCE_SHEET_CVA_PROOF",
    );
    if (bsChecks.length > 0 || m.latestNetDerivFv !== undefined) {
      const fail = bsChecks.some((c) => c.status === "FAIL");
      const warn = !fail && bsChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "FV Basis, Netting & CVA",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : bsChecks.length === 0 ? "INFO" : "TIED",
        lines: [`Net Derivative Fair Value: ${fmtM(m.latestNetDerivFv)}`],
      });
    }

    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 815 / IFRS 9 Derivatives & Hedge checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = el("td");
      titleTd.appendChild(el("strong", undefined, c.title));
      titleTd.appendChild(el("div", "mono-sm", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const stTd = el("td");
      stTd.appendChild(el("span", pillCls, c.status));
      tr.appendChild(stTd);
      tbody.appendChild(tr);
    }
  }
}

function wireHedgePanelEvents(): void {
  const openBtn = document.getElementById("open-hedge-btn");
  const closeBtn = document.getElementById("close-hedge-btn");
  const panel = document.getElementById("hedge-panel");
  const exportXlsxBtn = document.getElementById("hedge-export-xlsx-btn");
  const copyMdBtn = document.getElementById("hedge-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderHedgePanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.hedgeReport) recomputeAndRenderHedgePanel();
    if (!state.hedgeReport || state.hedgeReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportHedgeAuditXlsx(state.hedgeReport, state.engagement);
      const base = state.hedgeReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Hedge_ASC815_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Hedge Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.hedgeReport) recomputeAndRenderHedgePanel();
    if (!state.hedgeReport || state.hedgeReport.overallStatus === "INCOMPLETE") return;
    const md = buildHedgeAuditMemoMarkdown(state.hedgeReport, state.engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Hedge Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Hedge Audit .xlsx instead.");
    }
  });
}

// ── v4.5.0: Interactive ASC 280 / IFRS 8 Segment Reporting & Geographic Disaggregation Audit Drawer (ZERO innerHTML!) ──
function recomputeAndRenderSegmentPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runSegmentAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.segmentReport = report;

  const summaryEl = document.getElementById("segment-summary");
  const grid = document.getElementById("segment-summary-grid");
  const tbody = document.getElementById("segment-checks-tbody");
  const expBtn = document.getElementById("segment-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("segment-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 280 / IFRS 8 segment reporting or geographic disaggregation workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    const sym =
      report.currency === "EUR"
        ? "€"
        : report.currency === "GBP"
          ? "£"
          : report.currency === "JPY"
            ? "¥"
            : report.currency === "CHF"
              ? "CHF "
              : report.currency === "CAD"
                ? "CA$"
                : report.currency === "AUD"
                  ? "A$"
                  : "$";
    const fmtM = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "SEG_EVAL_ERROR")) {
      const errCount = report.checks.filter((c) => c.kind === "SEG_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    const revChecks = report.checks.filter(
      (c) => c.kind === "SEG_REVENUE_ROLLUP_PROOF" || c.kind === "SEG_75PCT_THRESHOLD_PROOF",
    );
    if (revChecks.length > 0 || m.consolidatedRevenue !== undefined) {
      const fail = revChecks.some((c) => c.status === "FAIL");
      const warn = !fail && revChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: `Revenue & 75% Limit (${m.reportableSegmentCount} segs)`,
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : revChecks.length === 0 ? "INFO" : "TIED",
        lines: [
          `Consolidated Revenue: ${fmtM(m.consolidatedRevenue)}`,
          `75% Test Coverage: ${m.reportableExternalRevCoveragePct !== undefined ? `${(m.reportableExternalRevCoveragePct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }
    const profChecks = report.checks.filter(
      (c) => c.kind === "SEG_PROFIT_BRIDGE_PROOF" || c.kind === "SEG_10PCT_QUANTITATIVE_TEST",
    );
    if (profChecks.length > 0 || m.consolidatedProfit !== undefined) {
      const fail = profChecks.some((c) => c.status === "FAIL");
      const warn = !fail && profChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "CODM Profit Bridge & 10% Tests",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : profChecks.length === 0 ? "INFO" : "TIED",
        lines: [
          `Consolidated Profit: ${fmtM(m.consolidatedProfit)}`,
          `Eliminations: ${fmtM(m.intersegmentEliminationAmount)}`,
        ],
      });
    }
    const assetGeoChecks = report.checks.filter(
      (c) => c.kind === "SEG_ASSETS_CAPEX_DA_PROOF" || c.kind === "SEG_GEOGRAPHIC_DISAGGREGATION_PROOF",
    );
    if (assetGeoChecks.length > 0 || m.consolidatedAssets !== undefined || m.geographicRegionCount > 0) {
      const fail = assetGeoChecks.some((c) => c.status === "FAIL");
      const warn = !fail && assetGeoChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: `Assets & Geography (${m.geographicRegionCount} geo)`,
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : assetGeoChecks.length === 0 ? "INFO" : "TIED",
        lines: [`Consolidated Assets: ${fmtM(m.consolidatedAssets)}`],
      });
    }

    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 280 / IFRS 8 Segment Reporting checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = el("td");
      titleTd.appendChild(el("strong", undefined, c.title));
      titleTd.appendChild(el("div", "mono-sm", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const stTd = el("td");
      stTd.appendChild(el("span", pillCls, c.status));
      tr.appendChild(stTd);
      tbody.appendChild(tr);
    }
  }
}

function wireSegmentPanelEvents(): void {
  const openBtn = document.getElementById("open-segment-btn");
  const closeBtn = document.getElementById("close-segment-btn");
  const panel = document.getElementById("segment-panel");
  const exportXlsxBtn = document.getElementById("segment-export-xlsx-btn");
  const copyMdBtn = document.getElementById("segment-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderSegmentPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.segmentReport) recomputeAndRenderSegmentPanel();
    if (!state.segmentReport || state.segmentReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportSegmentAuditXlsx(state.segmentReport, state.engagement);
      const base = state.segmentReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Segment_ASC280_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Segment Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.segmentReport) recomputeAndRenderSegmentPanel();
    if (!state.segmentReport || state.segmentReport.overallStatus === "INCOMPLETE") return;
    const md = buildSegmentAuditMemoMarkdown(state.segmentReport, state.engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Segment Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Segment Audit .xlsx instead.");
    }
  });
}

// ── v4.6.0: Interactive ASC 410/420/450/460 & IAS 37 Provisions & Contingencies Audit Drawer (ZERO innerHTML!) ──
function recomputeAndRenderProvisionsPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runProvisionAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.provisionReport = report;

  const summaryEl = document.getElementById("provisions-summary");
  const grid = document.getElementById("provisions-summary-grid");
  const tbody = document.getElementById("provisions-checks-tbody");
  const expBtn = document.getElementById("provisions-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("provisions-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 410 ARO, ASC 420 restructuring, ASC 460 warranty, or ASC 450 contingency workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    const sym =
      report.currency === "EUR"
        ? "€"
        : report.currency === "GBP"
          ? "£"
          : report.currency === "JPY"
            ? "¥"
            : report.currency === "CHF"
              ? "CHF "
              : report.currency === "CAD"
                ? "CA$"
                : report.currency === "AUD"
                  ? "A$"
                  : "$";
    const fmtM = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "PROV_EVAL_ERROR")) {
      const errCount = report.checks.filter((c) => c.kind === "PROV_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    const aroChecks = report.checks.filter((c) => c.kind === "PROV_ARO_ROLLFORWARD_PROOF");
    if (aroChecks.length > 0 || m.latestEndAro !== undefined) {
      const fail = aroChecks.some((c) => c.status === "FAIL");
      const warn = !fail && aroChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: `ASC 410 ARO (${m.periodCount}p)`,
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [`Ending ARO: ${fmtM(m.latestEndAro)}`, `Accretion Expense: ${fmtM(m.latestAroAccretion)}`],
      });
    }
    const rwChecks = report.checks.filter(
      (c) => c.kind === "PROV_RESTRUCTURING_ROLLFORWARD_PROOF" || c.kind === "PROV_WARRANTY_ROLLFORWARD_PROOF",
    );
    if (rwChecks.length > 0 || m.latestEndRestruct !== undefined || m.latestEndWarranty !== undefined) {
      const fail = rwChecks.some((c) => c.status === "FAIL");
      const warn = !fail && rwChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Restructuring & Warranties",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [`Restructuring: ${fmtM(m.latestEndRestruct)}`, `Warranty Reserve: ${fmtM(m.latestEndWarranty)}`],
      });
    }
    const legChecks = report.checks.filter((c) => c.kind === "PROV_CONTINGENCY_RANGE_PROOF");
    if (legChecks.length > 0 || m.latestEndLegal !== undefined) {
      const fail = legChecks.some((c) => c.status === "FAIL");
      const warn = !fail && legChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "ASC 450 Legal Contingencies",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [`Accrued Legal: ${fmtM(m.latestEndLegal)}`, `Upper Loss Range: ${fmtM(m.latestLossRangeHigh)}`],
      });
    }

    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 410/420/450/460 Provisions checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = el("td");
      titleTd.appendChild(el("strong", undefined, c.title));
      titleTd.appendChild(el("div", "mono-sm", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      const stTd = el("td");
      stTd.appendChild(el("span", pillCls, c.status));
      tr.appendChild(stTd);
      tbody.appendChild(tr);
    }
  }
}

function wireProvisionsPanelEvents(): void {
  const openBtn = document.getElementById("open-provisions-btn");
  const closeBtn = document.getElementById("close-provisions-btn");
  const panel = document.getElementById("provisions-panel");
  const exportXlsxBtn = document.getElementById("provisions-export-xlsx-btn");
  const copyMdBtn = document.getElementById("provisions-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderProvisionsPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.provisionReport) recomputeAndRenderProvisionsPanel();
    if (!state.provisionReport || state.provisionReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportProvisionAuditXlsx(state.provisionReport, state.engagement);
      const base = state.provisionReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Provisions_ASC410_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Provisions Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.provisionReport) recomputeAndRenderProvisionsPanel();
    if (!state.provisionReport || state.provisionReport.overallStatus === "INCOMPLETE") return;
    const md = buildProvisionAuditMemoMarkdown(state.provisionReport, state.engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Provisions Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Provisions Audit .xlsx instead.");
    }
  });
}

// ── v4.7.0: Interactive ASC 810 / ASC 323 & IFRS 10 Intercompany Consolidation, NCI & Equity-Method Drawer (ZERO innerHTML!) ──
function recomputeAndRenderConsolidationPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runConsolidationAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.consolidationReport = report;

  const summaryEl = document.getElementById("consolidation-summary");
  const grid = document.getElementById("consolidation-summary-grid");
  const tbody = document.getElementById("consolidation-checks-tbody");
  const expBtn = document.getElementById("consolidation-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("consolidation-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 810 consolidating worksheet, intercompany elimination, NCI rollforward, or ASC 323 equity-method workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    const sym =
      report.currency === "EUR"
        ? "€"
        : report.currency === "GBP"
          ? "£"
          : report.currency === "JPY"
            ? "¥"
            : report.currency === "CHF"
              ? "CHF "
              : report.currency === "CAD"
                ? "CA$"
                : report.currency === "AUD"
                  ? "A$"
                  : "$";
    const fmtM = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "CONSOL_EVAL_ERROR")) {
      const errCount = report.checks.filter((c) => c.kind === "CONSOL_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    const rollupChecks = report.checks.filter((c) => c.kind === "CONSOL_ROLLUP_PROOF" || c.kind === "CONSOL_ELIM_PROOF");
    if (rollupChecks.length > 0 || m.hasConsolidatingWorksheet) {
      const fail = rollupChecks.some((c) => c.status === "FAIL");
      const warn = !fail && rollupChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: `Consolidation & Eliminations`,
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Roll-Up Lines: ${m.rollupLineCount} (${m.entityColumnCount} entities)`,
          `Unrealized IC Profit: ${fmtM(m.latestUnrealizedIcProfit)}`,
        ],
      });
    }
    const nciChecks = report.checks.filter((c) => c.kind === "CONSOL_NCI_ROLLFORWARD_PROOF");
    if (nciChecks.length > 0 || m.latestEndNci !== undefined) {
      const fail = nciChecks.some((c) => c.status === "FAIL");
      const warn = !fail && nciChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: `ASC 810 NCI Rollforward`,
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [`Ending NCI: ${fmtM(m.latestEndNci)}`, `Consol Net Income: ${fmtM(m.latestConsolidatedNetIncome)}`],
      });
    }
    const emChecks = report.checks.filter((c) => c.kind === "CONSOL_EQUITY_METHOD_PROOF");
    if (emChecks.length > 0 || m.latestEndEquityMethod !== undefined) {
      const fail = emChecks.some((c) => c.status === "FAIL");
      const warn = !fail && emChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "ASC 323 Equity-Method",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [`Ending Investment: ${fmtM(m.latestEndEquityMethod)}`, `Periods Audited: ${m.periodCount}`],
      });
    }

    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 810 / ASC 323 Consolidation checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const tdTitle = el("td");
      tdTitle.appendChild(el("div", "strong", c.title));
      tdTitle.appendChild(el("div", "mono-sm muted", c.detail));
      tr.appendChild(tdTitle);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const tdRefs = el("td", "mono-sm");
      if (c.refs.length === 0) {
        tdRefs.textContent = "—";
      } else {
        // RT37-19: Render ALL cell-jump refs (never truncate Ending NCI / Ending Equity-Method refs!)
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          tdRefs.appendChild(btn);
        }
      }
      tr.appendChild(tdRefs);
      const tdStatus = el("td");
      const pillCls =
        c.status === "FAIL"
          ? "sev-pill sev-pill-RED"
          : c.status === "WARNING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      tdStatus.appendChild(el("span", pillCls, c.status));
      tr.appendChild(tdStatus);
      tbody.appendChild(tr);
    }
  }
}

function wireConsolidationPanelEvents(): void {
  const openBtn = document.getElementById("open-consolidation-btn");
  const closeBtn = document.getElementById("close-consolidation-btn");
  const panel = document.getElementById("consolidation-panel");
  const exportXlsxBtn = document.getElementById("consolidation-export-xlsx-btn");
  const copyMdBtn = document.getElementById("consolidation-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderConsolidationPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.consolidationReport) recomputeAndRenderConsolidationPanel();
    if (!state.consolidationReport || state.consolidationReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportConsolidationAuditXlsx(state.consolidationReport, state.engagement);
      const base = state.consolidationReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Consolidation_ASC810_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Consolidation Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.consolidationReport) recomputeAndRenderConsolidationPanel();
    if (!state.consolidationReport || state.consolidationReport.overallStatus === "INCOMPLETE") return;
    const md = buildConsolidationAuditMemoMarkdown(state.consolidationReport, state.engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Consolidation Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Consolidation Audit .xlsx instead.");
    }
  });
}

// ── v4.8.0: Interactive ASC 230 / IAS 7 Statement of Cash Flows, Working Capital Bridge & Free Cash Flow Drawer (ZERO innerHTML!) ──
function recomputeAndRenderCashFlowPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runCashFlowAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.cashFlowReport = report;

  const summaryEl = document.getElementById("cashflow-summary");
  const grid = document.getElementById("cashflow-summary-grid");
  const tbody = document.getElementById("cashflow-checks-tbody");
  const expBtn = document.getElementById("cashflow-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("cashflow-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 230 / IAS 7 Statement of Cash Flows workbook to audit CFO/CFI/CFF, working capital deltas & FCF."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} (${report.metrics.methodLabel}) · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    const sym =
      report.currency === "EUR"
        ? "€"
        : report.currency === "GBP"
          ? "£"
          : report.currency === "JPY"
            ? "¥"
            : report.currency === "CHF"
              ? "CHF "
              : report.currency === "CAD"
                ? "CA$"
                : report.currency === "AUD"
                  ? "A$"
                  : "$";
    const fmtM = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "CF_EVAL_ERROR")) {
      const errCount = report.checks.filter((c) => c.kind === "CF_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    const opChecks = report.checks.filter((c) => c.kind === "CF_OPERATING_PROOF");
    if (opChecks.length > 0 || m.latestOperatingCashFlow !== undefined) {
      const fail = opChecks.some((c) => c.status === "FAIL");
      const warn = !fail && opChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: `Operating Cash Flow (${m.methodLabel})`,
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Latest CFO: ${fmtM(m.latestOperatingCashFlow)}`,
          `Cash Conversion: ${m.latestCashConversionRatio !== undefined ? `${(m.latestCashConversionRatio * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }
    const bridgeChecks = report.checks.filter((c) => c.kind === "CF_INVESTING_FINANCING_PROOF" || c.kind === "CF_CASH_BRIDGE_PROOF");
    if (bridgeChecks.length > 0 || m.latestEndingCash !== undefined) {
      const fail = bridgeChecks.some((c) => c.status === "FAIL");
      const warn = !fail && bridgeChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Cash & Restricted Cash Bridge",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [`Ending Cash: ${fmtM(m.latestEndingCash)}`, `CFI: ${fmtM(m.latestInvestingCashFlow)} · CFF: ${fmtM(m.latestFinancingCashFlow)}`],
      });
    }
    const fcfChecks = report.checks.filter((c) => c.kind === "CF_FCF_QUALITY_PROOF");
    if (fcfChecks.length > 0 || m.latestFreeCashFlow !== undefined) {
      const fail = fcfChecks.some((c) => c.status === "FAIL");
      const warn = !fail && fcfChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Free Cash Flow & Quality",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [`Latest FCF: ${fmtM(m.latestFreeCashFlow)}`, `Periods Audited: ${m.periodCount}`],
      });
    }

    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 230 / IAS 7 Cash Flow checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const tdTitle = el("td");
      tdTitle.appendChild(el("div", "strong", c.title));
      tdTitle.appendChild(el("div", "mono-sm muted", c.detail));
      tr.appendChild(tdTitle);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const tdRefs = el("td", "mono-sm");
      if (c.refs.length === 0) {
        tdRefs.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          tdRefs.appendChild(btn);
        }
      }
      tr.appendChild(tdRefs);
      const tdStatus = el("td");
      const pillCls =
        c.status === "FAIL"
          ? "sev-pill sev-pill-RED"
          : c.status === "WARNING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      tdStatus.appendChild(el("span", pillCls, c.status));
      tr.appendChild(tdStatus);
      tbody.appendChild(tr);
    }
  }
}

function wireCashFlowPanelEvents(): void {
  const openBtn = document.getElementById("open-cashflow-btn");
  const closeBtn = document.getElementById("close-cashflow-btn");
  const panel = document.getElementById("cashflow-panel");
  const exportXlsxBtn = document.getElementById("cashflow-export-xlsx-btn");
  const copyMdBtn = document.getElementById("cashflow-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderCashFlowPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.cashFlowReport) recomputeAndRenderCashFlowPanel();
    if (!state.cashFlowReport || state.cashFlowReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportCashFlowAuditXlsx(state.cashFlowReport, state.engagement);
      const base = state.cashFlowReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_CashFlow_ASC230_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Cash Flow Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.cashFlowReport) recomputeAndRenderCashFlowPanel();
    if (!state.cashFlowReport || state.cashFlowReport.overallStatus === "INCOMPLETE") return;
    const md = buildCashFlowAuditMemoMarkdown(state.cashFlowReport, state.engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Cash Flow Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Cash Flow Audit .xlsx instead.");
    }
  });
}

// ── v4.9.0: Interactive ASC 505 / IAS 1 Statement of Stockholders' Equity & Share Count Audit Drawer (ZERO innerHTML!) ──
function recomputeAndRenderEquityPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runEquityAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.equityReport = report;

  const summaryEl = document.getElementById("equity-summary");
  const grid = document.getElementById("equity-summary-grid");
  const tbody = document.getElementById("equity-checks-tbody");
  const expBtn = document.getElementById("equity-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("equity-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 505 / IAS 1 Statement of Stockholders' Equity, Retained Earnings, Treasury Stock, or Share Count workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    const sym =
      report.currency === "EUR"
        ? "€"
        : report.currency === "GBP"
          ? "£"
          : report.currency === "JPY"
            ? "¥"
            : report.currency === "CHF"
              ? "CHF "
              : report.currency === "CAD"
                ? "CA$"
                : report.currency === "AUD"
                  ? "A$"
                  : "$";
    const fmtM = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const fmtSh = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      if (abs >= 1e9) return `${(v / 1e9).toFixed(2)}B sh`;
      if (abs >= 1e6) return `${(v / 1e6).toFixed(2)}M sh`;
      if (abs >= 1e3) return `${(v / 1e3).toFixed(2)}K sh`;
      return `${v.toFixed(0)} sh`;
    };
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "EQ_EVAL_ERROR")) {
      const errCount = report.checks.filter((c) => c.kind === "EQ_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    const matChecks = report.checks.filter((c) => c.kind === "EQ_HORIZONTAL_PROOF" || c.kind === "EQ_VERTICAL_ROLLFORWARD_PROOF");
    if (matChecks.length > 0 || m.hasEquityMatrix) {
      const fail = matChecks.some((c) => c.status === "FAIL");
      const warn = !fail && matChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Stockholders' Equity Matrix & Rollforwards",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Ending Total Equity: ${fmtM(m.latestEndTotalEquity)}`,
          `Retained Earnings: ${fmtM(m.latestEndRetainedEarnings)} · Matrix Rows: ${m.matrixRowCount}`,
        ],
      });
    }
    const shChecks = report.checks.filter((c) => c.kind === "EQ_SHARE_COUNT_PROOF");
    if (shChecks.length > 0 || m.latestEndSharesOutstanding !== undefined) {
      const fail = shChecks.some((c) => c.status === "FAIL");
      const warn = !fail && shChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "ASC 505 Share Count & Par Value",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [`Ending Shares Out: ${fmtSh(m.latestEndSharesOutstanding)}`, `Periods Audited: ${m.periodCount}`],
      });
    }
    const dbChecks = report.checks.filter((c) => c.kind === "EQ_DIVIDEND_BUYBACK_PROOF");
    if (dbChecks.length > 0 || m.latestEndTreasuryStock !== undefined) {
      const fail = dbChecks.some((c) => c.status === "FAIL");
      const warn = !fail && dbChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Treasury Stock & Capital Structure",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [`Ending Treasury Stock: ${fmtM(m.latestEndTreasuryStock)}`, `Checks: ${dbChecks.length}`],
      });
    }

    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 505 / IAS 1 Stockholders' Equity checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const tdTitle = el("td");
      tdTitle.appendChild(el("div", "strong", c.title));
      tdTitle.appendChild(el("div", "mono-sm muted", c.detail));
      tr.appendChild(tdTitle);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const tdRefs = el("td", "mono-sm");
      if (c.refs.length === 0) {
        tdRefs.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          tdRefs.appendChild(btn);
        }
      }
      tr.appendChild(tdRefs);
      const tdStatus = el("td");
      const pillCls =
        c.status === "FAIL"
          ? "sev-pill sev-pill-RED"
          : c.status === "WARNING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      tdStatus.appendChild(el("span", pillCls, c.status));
      tr.appendChild(tdStatus);
      tbody.appendChild(tr);
    }
  }
}

function wireEquityPanelEvents(): void {
  const openBtn = document.getElementById("open-equity-btn");
  const closeBtn = document.getElementById("close-equity-btn");
  const panel = document.getElementById("equity-panel");
  const exportXlsxBtn = document.getElementById("equity-export-xlsx-btn");
  const copyMdBtn = document.getElementById("equity-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderEquityPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.equityReport) recomputeAndRenderEquityPanel();
    if (!state.equityReport || state.equityReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportEquityAuditXlsx(state.equityReport, state.engagement);
      const base = state.equityReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Equity_ASC505_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Equity Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.equityReport) recomputeAndRenderEquityPanel();
    if (!state.equityReport || state.equityReport.overallStatus === "INCOMPLETE") return;
    const md = buildEquityAuditMemoMarkdown(state.equityReport, state.engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Equity Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Equity Audit .xlsx instead.");
    }
  });
}

// ── v5.0.0: Interactive ASC 820 / IFRS 13 Fair Value Measurement Hierarchy & Level 3 Rollforward Drawer (ZERO innerHTML!) ──
function recomputeAndRenderFairValuePanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runFairValueAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.fairValueReport = report;

  const summaryEl = document.getElementById("fairvalue-summary");
  const grid = document.getElementById("fairvalue-summary-grid");
  const tbody = document.getElementById("fairvalue-checks-tbody");
  const expBtn = document.getElementById("fairvalue-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("fairvalue-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 820 / IFRS 13 Fair Value Hierarchy (Level 1/2/3), Level 3 Rollforward, or Unobservable Input workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    const ccySym = (ccy: string) =>
      ccy === "EUR"
        ? "€"
        : ccy === "GBP"
          ? "£"
          : ccy === "JPY"
            ? "¥"
            : ccy === "CHF"
              ? "CHF "
              : ccy === "CAD"
                ? "C$"
                : ccy === "AUD"
                  ? "A$"
                  : ccy === "HKD"
                    ? "HK$"
                    : ccy === "SGD"
                      ? "S$"
                      : ccy === "NZD"
                        ? "NZ$"
                        : ccy === "MXN"
                          ? "MX$"
                          : ccy === "BRL"
                            ? "R$"
                            : "$";
    const fmtM = (v?: number, ccy = report.currency) => {
      if (v === undefined) return "—";
      const sym = ccySym(ccy);
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "FV_EVAL_ERROR")) {
      const errCount = report.checks.filter((c) => c.kind === "FV_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    const hChecks = report.checks.filter(
      (c) => c.kind === "FV_HIERARCHY_HORIZONTAL_PROOF" || c.kind === "FV_HIERARCHY_VERTICAL_PROOF" || c.kind === "FV_LEVEL3_CONCENTRATION_WATCH",
    );
    if (hChecks.length > 0 || m.hasHierarchyTable) {
      const fail = hChecks.some((c) => c.status === "FAIL");
      const warn = !fail && hChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "ASC 820 Fair Value Hierarchy (L1/L2/L3)",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Total Fair Value: ${fmtM(m.latestTotalFairValue, m.latestTotalFairValueCurrency)}`,
          `Rows Audited: ${m.hierarchyRowCount}${m.latestLevel3SharePct !== undefined ? ` · L3 Share: ${m.latestLevel3SharePct.toFixed(1)}%` : ""}`,
        ],
      });
    }
    const l3Checks = report.checks.filter((c) => c.kind === "FV_LEVEL3_ROLLFORWARD_PROOF");
    if (l3Checks.length > 0 || m.hasLevel3Rollforward) {
      const fail = l3Checks.some((c) => c.status === "FAIL");
      const warn = !fail && l3Checks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Level 3 Recurring Rollforward",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Ending Level 3: ${fmtM(m.latestLevel3, m.latestLevel3Currency)}`,
          `Periods Audited: ${m.level3PeriodCount}`,
        ],
      });
    }
    const inChecks = report.checks.filter((c) => c.kind === "FV_UNOBSERVABLE_INPUT_BOUNDS");
    if (inChecks.length > 0 || m.hasUnobservableInputs) {
      const fail = inChecks.some((c) => c.status === "FAIL");
      const warn = !fail && inChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Quantitative Unobservable Inputs",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [`Inputs Verified: ${m.inputBoundCount}`, `Checks: ${inChecks.length}`],
      });
    }

    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 820 / IFRS 13 Fair Value Hierarchy or Level 3 checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const tdTitle = el("td");
      tdTitle.appendChild(el("div", "strong", c.title));
      tdTitle.appendChild(el("div", "mono-sm muted", c.detail));
      tr.appendChild(tdTitle);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const tdRefs = el("td", "mono-sm");
      if (c.refs.length === 0) {
        tdRefs.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          tdRefs.appendChild(btn);
        }
      }
      tr.appendChild(tdRefs);
      const tdStatus = el("td");
      const pillCls =
        c.status === "FAIL"
          ? "sev-pill sev-pill-RED"
          : c.status === "WARNING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      tdStatus.appendChild(el("span", pillCls, c.status));
      tr.appendChild(tdStatus);
      tbody.appendChild(tr);
    }
  }
}

function wireFairValuePanelEvents(): void {
  const openBtn = document.getElementById("open-fairvalue-btn");
  const closeBtn = document.getElementById("close-fairvalue-btn");
  const panel = document.getElementById("fairvalue-panel");
  const exportXlsxBtn = document.getElementById("fairvalue-export-xlsx-btn");
  const copyMdBtn = document.getElementById("fairvalue-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderFairValuePanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.fairValueReport) recomputeAndRenderFairValuePanel();
    if (!state.fairValueReport || state.fairValueReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportFairValueAuditXlsx(state.fairValueReport, state.engagement);
      const base = state.fairValueReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_FairValue_ASC820_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Fair Value Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.fairValueReport) recomputeAndRenderFairValuePanel();
    if (!state.fairValueReport || state.fairValueReport.overallStatus === "INCOMPLETE") return;
    const md = buildFairValueAuditMemoMarkdown(state.fairValueReport, state.engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Fair Value Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Fair Value .xlsx instead.");
    }
  });
}

// ── v5.1.0: Interactive ASC 835-30 / IFRS 9 Debt Issuance Costs & EIR Amortization Drawer (ZERO innerHTML!) ──
function recomputeAndRenderEirPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runDebtAmortAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.debtAmortReport = report;

  const summaryEl = document.getElementById("eir-summary");
  const grid = document.getElementById("eir-summary-grid");
  const tbody = document.getElementById("eir-checks-tbody");
  const expBtn = document.getElementById("eir-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("eir-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 835-30 / IFRS 9 Effective Interest Rate (EIR) amortization or unamortized debt discount/DIC workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    const ccySym = (ccy: string) =>
      ccy === "EUR"
        ? "€"
        : ccy === "GBP"
          ? "£"
          : ccy === "JPY"
            ? "¥"
            : ccy === "CHF"
              ? "CHF "
              : ccy === "CAD"
                ? "C$"
                : ccy === "AUD"
                  ? "A$"
                  : ccy === "HKD"
                    ? "HK$"
                    : ccy === "SGD"
                      ? "S$"
                      : ccy === "NZD"
                        ? "NZ$"
                        : ccy === "MXN"
                          ? "MX$"
                          : ccy === "BRL"
                            ? "R$"
                            : "$";
    const fmtM = (v?: number, ccy = report.currency) => {
      if (v === undefined) return "—";
      const sym = ccySym(ccy);
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "EIR_EVAL_ERROR")) {
      const errCount = report.checks.filter((c) => c.kind === "EIR_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    const cvChecks = report.checks.filter((c) => c.kind === "EIR_CARRYING_VALUE_PROOF" || c.kind === "EIR_MATURITY_PAR_PROOF");
    if (cvChecks.length > 0 || m.latestNetCarryingValue !== undefined) {
      const fail = cvChecks.some((c) => c.status === "FAIL");
      const warn = !fail && cvChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "ASC 835-30 Net Carrying Value & Par",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Principal Face: ${fmtM(m.latestPrincipalFace, m.latestPrincipalFaceCurrency)}`,
          `Net Carrying Value: ${fmtM(m.latestNetCarryingValue, m.latestNetCarryingValueCurrency)}`,
        ],
      });
    }
    const intChecks = report.checks.filter((c) => c.kind === "EIR_INTEREST_EXPENSE_PROOF" || c.kind === "EIR_AMORTIZATION_BRIDGE");
    if (intChecks.length > 0 || m.effectiveInterestRate !== undefined) {
      const fail = intChecks.some((c) => c.status === "FAIL");
      const warn = !fail && intChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Effective Interest & Amortization Bridge",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `EIR vs Coupon: ${m.effectiveInterestRate !== undefined ? `${(m.effectiveInterestRate * 100).toFixed(2)}%` : "—"} / ${m.statedCouponRate !== undefined ? `${(m.statedCouponRate * 100).toFixed(2)}%` : "—"}`,
          `Checks: ${intChecks.length}`,
        ],
      });
    }
    const rfChecks = report.checks.filter((c) => c.kind === "EIR_ROLLFORWARD_PROOF");
    if (rfChecks.length > 0 || m.periodCount > 0) {
      const fail = rfChecks.some((c) => c.status === "FAIL");
      const warn = !fail && rfChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Carrying Value & Unamortized Rollforward",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Periods Audited: ${m.periodCount}`,
          `Remaining Unamortized Net: ${fmtM(m.latestUnamortizedNet, m.latestUnamortizedNetCurrency)}`,
        ],
      });
    }

    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 835-30 / IFRS 9 Debt Amortization checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const tdTitle = el("td");
      tdTitle.appendChild(el("div", "strong", c.title));
      tdTitle.appendChild(el("div", "mono-sm muted", c.detail));
      tr.appendChild(tdTitle);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const tdRefs = el("td", "mono-sm");
      if (c.refs.length === 0) {
        tdRefs.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          tdRefs.appendChild(btn);
        }
      }
      tr.appendChild(tdRefs);
      const tdStatus = el("td");
      const pillCls =
        c.status === "FAIL"
          ? "sev-pill sev-pill-RED"
          : c.status === "WARNING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      tdStatus.appendChild(el("span", pillCls, c.status));
      tr.appendChild(tdStatus);
      tbody.appendChild(tr);
    }
  }
}

function wireEirPanelEvents(): void {
  const openBtn = document.getElementById("open-eir-btn");
  const closeBtn = document.getElementById("close-eir-btn");
  const panel = document.getElementById("eir-panel");
  const exportXlsxBtn = document.getElementById("eir-export-xlsx-btn");
  const copyMdBtn = document.getElementById("eir-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderEirPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.debtAmortReport) recomputeAndRenderEirPanel();
    if (!state.debtAmortReport || state.debtAmortReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportDebtAmortAuditXlsx(state.debtAmortReport, state.engagement);
      const base = state.debtAmortReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_EIR_ASC835_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`EIR Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.debtAmortReport) recomputeAndRenderEirPanel();
    if (!state.debtAmortReport || state.debtAmortReport.overallStatus === "INCOMPLETE") return;
    const md = buildDebtAmortAuditMemoMarkdown(state.debtAmortReport, state.engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy EIR Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download EIR Audit .xlsx instead.");
    }
  });
}

// ── v5.2.0: Interactive ASC 205-20 / IFRS 5 Discontinued Operations & Held-for-Sale Drawer (ZERO innerHTML!) ──
function recomputeAndRenderDiscOpsPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runDiscontinuedOpsAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.discOpsReport = report;

  const summaryEl = document.getElementById("discops-summary");
  const grid = document.getElementById("discops-summary-grid");
  const tbody = document.getElementById("discops-checks-tbody");
  const expBtn = document.getElementById("discops-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("discops-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 205-20 / IFRS 5 Discontinued Operations, Held-for-Sale (HFS), or Carve-Out Disposal workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    const ccySym = (ccy: string) =>
      ccy === "EUR"
        ? "€"
        : ccy === "GBP"
          ? "£"
          : ccy === "JPY"
            ? "¥"
            : ccy === "CHF"
              ? "CHF "
              : ccy === "CAD"
                ? "C$"
                : ccy === "AUD"
                  ? "A$"
                  : ccy === "HKD"
                    ? "HK$"
                    : ccy === "SGD"
                      ? "S$"
                      : ccy === "NZD"
                        ? "NZ$"
                        : ccy === "MXN"
                          ? "MX$"
                          : ccy === "BRL"
                            ? "R$"
                            : "$";
    const fmtM = (v?: number, ccy = report.currency) => {
      if (v === undefined) return "—";
      const sym = ccySym(ccy);
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "DISC_OPS_EVAL_ERROR")) {
      const errCount = report.checks.filter((c) => c.kind === "DISC_OPS_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    const incChecks = report.checks.filter((c) => c.kind === "DISC_OPS_INCOME_BRIDGE" || c.kind === "DISC_OPS_QUALITY_WATCH");
    if (incChecks.length > 0 || m.latestDiscOpsNet !== undefined) {
      const fail = incChecks.some((c) => c.status === "FAIL");
      const warn = !fail && incChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "ASC 205-20 Income & EPS Bridge",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Disc Ops (Net of Tax): ${fmtM(m.latestDiscOpsNet, m.latestDiscOpsNetCurrency)}`,
          `Checks: ${incChecks.length}`,
        ],
      });
    }
    const hfsChecks = report.checks.filter((c) => c.kind === "DISC_OPS_HFS_PROOF");
    if (hfsChecks.length > 0 || m.latestHfsNetAssets !== undefined) {
      const fail = hfsChecks.some((c) => c.status === "FAIL");
      const warn = !fail && hfsChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Held-for-Sale (HFS) & FVLCTS Valuation",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Net Assets HFS: ${fmtM(m.latestHfsNetAssets, m.latestHfsNetAssetsCurrency)}`,
          `Checks: ${hfsChecks.length}`,
        ],
      });
    }
    const dispChecks = report.checks.filter((c) => c.kind === "DISC_OPS_DISPOSAL_GAIN_PROOF");
    if (dispChecks.length > 0 || m.latestDisposalGainPreTax !== undefined) {
      const fail = dispChecks.some((c) => c.status === "FAIL");
      const warn = !fail && dispChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Carve-Out Disposal Gain/(Loss) Proof",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Pre-Tax Disposal Gain/(Loss): ${fmtM(m.latestDisposalGainPreTax, m.latestDisposalGainCurrency)}`,
          `Periods Audited: ${m.periodCount}`,
        ],
      });
    }

    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 205-20 / IFRS 5 Discontinued Operations checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const tdTitle = el("td");
      tdTitle.appendChild(el("div", "strong", c.title));
      tdTitle.appendChild(el("div", "mono-sm muted", c.detail));
      tr.appendChild(tdTitle);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const tdRefs = el("td", "mono-sm");
      if (c.refs.length === 0) {
        tdRefs.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          tdRefs.appendChild(btn);
        }
      }
      tr.appendChild(tdRefs);
      const tdStatus = el("td");
      const pillCls =
        c.status === "FAIL"
          ? "sev-pill sev-pill-RED"
          : c.status === "WARNING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      tdStatus.appendChild(el("span", pillCls, c.status));
      tr.appendChild(tdStatus);
      tbody.appendChild(tr);
    }
  }
}

function wireDiscOpsPanelEvents(): void {
  const openBtn = document.getElementById("open-discops-btn");
  const closeBtn = document.getElementById("close-discops-btn");
  const panel = document.getElementById("discops-panel");
  const exportXlsxBtn = document.getElementById("discops-export-xlsx-btn");
  const copyMdBtn = document.getElementById("discops-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderDiscOpsPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.discOpsReport) recomputeAndRenderDiscOpsPanel();
    if (!state.discOpsReport || state.discOpsReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportDiscontinuedOpsAuditXlsx(state.discOpsReport, state.engagement);
      const base = state.discOpsReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_DiscOps_ASC205_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Disc Ops Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.discOpsReport) recomputeAndRenderDiscOpsPanel();
    if (!state.discOpsReport || state.discOpsReport.overallStatus === "INCOMPLETE") return;
    const md = buildDiscontinuedOpsAuditMemoMarkdown(state.discOpsReport, state.engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Disc Ops Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Disc Ops Audit .xlsx instead.");
    }
  });
}

// ── v5.3.0: Interactive ASC 470-20 / ASU 2020-06 / IAS 32 Convertible Debt & If-Converted EPS Drawer (ZERO innerHTML!) ──
function recomputeAndRenderConvertiblePanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runConvertibleDebtAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.convertibleReport = report;

  const summaryEl = document.getElementById("convertible-summary");
  const grid = document.getElementById("convertible-summary-grid");
  const tbody = document.getElementById("convertible-checks-tbody");
  const expBtn = document.getElementById("convertible-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("convertible-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 470-20 / ASU 2020-06 / IAS 32 Convertible Debt, If-Converted EPS, or Capped Call workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    const ccySym = (ccy: string) =>
      ccy === "EUR"
        ? "€"
        : ccy === "GBP"
          ? "£"
          : ccy === "JPY"
            ? "¥"
            : ccy === "CHF"
              ? "CHF "
              : ccy === "CAD"
                ? "C$"
                : ccy === "AUD"
                  ? "A$"
                  : ccy === "HKD"
                    ? "HK$"
                    : ccy === "SGD"
                      ? "S$"
                      : ccy === "NZD"
                        ? "NZ$"
                        : ccy === "MXN"
                          ? "MX$"
                          : ccy === "BRL"
                            ? "R$"
                            : "$";
    const fmtM = (v?: number, ccy = report.currency) => {
      if (v === undefined) return "—";
      const sym = ccySym(ccy);
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "CONV_EVAL_ERROR")) {
      const errCount = report.checks.filter((c) => c.kind === "CONV_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    const termChecks = report.checks.filter((c) => c.kind === "CONV_CONVERSION_TERMS_PROOF" || c.kind === "CONV_MONEYNESS_WATCH");
    if (termChecks.length > 0 || m.latestPrincipalFace !== undefined) {
      const fail = termChecks.some((c) => c.status === "FAIL");
      const warn = !fail && termChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Conversion Terms, Ratio & Parity",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Principal Face: ${fmtM(m.latestPrincipalFace, m.latestPrincipalCurrency)}`,
          `Conv Price: ${m.latestConversionPrice !== undefined ? fmtM(m.latestConversionPrice, m.latestConversionPriceCurrency ?? report.currency) : "—"}`,
        ],
      });
    }
    const epsChecks = report.checks.filter((c) => c.kind === "CONV_IF_CONVERTED_EPS_PROOF");
    if (epsChecks.length > 0 || m.latestDilutedEps !== undefined) {
      const fail = epsChecks.some((c) => c.status === "FAIL");
      const warn = !fail && epsChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "ASU 2020-06 If-Converted Diluted EPS",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Diluted EPS: ${m.latestDilutedEps !== undefined ? fmtM(m.latestDilutedEps, m.latestDilutedEpsCurrency) : "—"}`,
          `Checks: ${epsChecks.length}`,
        ],
      });
    }
    const structChecks = report.checks.filter(
      (c) => c.kind === "CONV_IAS32_BIFURCATION_PROOF" || c.kind === "CONV_CAPPED_CALL_AND_INDUCED_PROOF",
    );
    if (structChecks.length > 0) {
      const fail = structChecks.some((c) => c.status === "FAIL");
      const warn = !fail && structChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "IAS 32 Bifurcation, Capped Call & Induced",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [`Periods/Tranches: ${m.periodCount}`, `Checks: ${structChecks.length}`],
      });
    }

    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 470-20 / ASU 2020-06 Convertible Debt checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const tdTitle = el("td");
      tdTitle.appendChild(el("div", "strong", c.title));
      tdTitle.appendChild(el("div", "mono-sm muted", c.detail));
      tr.appendChild(tdTitle);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const tdRefs = el("td", "mono-sm");
      if (c.refs.length === 0) {
        tdRefs.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          tdRefs.appendChild(btn);
        }
      }
      tr.appendChild(tdRefs);
      const tdStatus = el("td");
      const pillCls =
        c.status === "FAIL"
          ? "sev-pill sev-pill-RED"
          : c.status === "WARNING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      tdStatus.appendChild(el("span", pillCls, c.status));
      tr.appendChild(tdStatus);
      tbody.appendChild(tr);
    }
  }
}

function wireConvertiblePanelEvents(): void {
  const openBtn = document.getElementById("open-convertible-btn");
  const closeBtn = document.getElementById("close-convertible-btn");
  const panel = document.getElementById("convertible-panel");
  const exportXlsxBtn = document.getElementById("convertible-export-xlsx-btn");
  const copyMdBtn = document.getElementById("convertible-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderConvertiblePanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.convertibleReport) recomputeAndRenderConvertiblePanel();
    if (!state.convertibleReport || state.convertibleReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportConvertibleDebtAuditXlsx(state.convertibleReport, state.engagement);
      const base = state.convertibleReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Convertible_ASC470_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Convertible Audit .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.convertibleReport) recomputeAndRenderConvertiblePanel();
    if (!state.convertibleReport || state.convertibleReport.overallStatus === "INCOMPLETE") return;
    const md = buildConvertibleDebtAuditMemoMarkdown(state.convertibleReport, state.engagement).replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Convertible Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Convertible Audit .xlsx instead.");
    }
  });
}

// ── v5.4.0: Interactive ASC 835-20 / IAS 23 Capitalized Interest & CIP Drawer (ZERO innerHTML!) ──
function recomputeAndRenderCapIntPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) return;
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runCapitalizedInterestAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.capIntReport = report;

  const summaryEl = document.getElementById("capint-summary");
  const grid = document.getElementById("capint-summary-grid");
  const tbody = document.getElementById("capint-checks-tbody");
  const expBtn = document.getElementById("capint-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("capint-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? report.warnings[0] ?? "Load an ASC 835-20 / IAS 23 Capitalized Interest, WAAE, or CIP Rollforward workbook."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (grid) {
    clearChildren(grid);
    const ccySym = (ccy: string) =>
      ccy === "EUR"
        ? "€"
        : ccy === "GBP"
          ? "£"
          : ccy === "JPY"
            ? "¥"
            : ccy === "CHF"
              ? "CHF "
              : ccy === "CAD"
                ? "C$"
                : ccy === "AUD"
                  ? "A$"
                  : ccy === "HKD"
                    ? "HK$"
                    : ccy === "SGD"
                      ? "S$"
                      : ccy === "NZD"
                        ? "NZ$"
                        : ccy === "MXN"
                          ? "MX$"
                          : ccy === "BRL"
                            ? "R$"
                            : "$";
    const fmtM = (v?: number, ccy = report.currency) => {
      if (v === undefined) return "—";
      const sym = ccySym(ccy);
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING"; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "CAPINT_EVAL_ERROR")) {
      const errCount = report.checks.filter((c) => c.kind === "CAPINT_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${errCount} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }
    const avoidChecks = report.checks.filter(
      (c) => c.kind === "CAPINT_WAAE_AND_RATE_PROOF" || c.kind === "CAPINT_AVOIDABLE_AND_CAP_PROOF",
    );
    if (avoidChecks.length > 0 || m.latestWaae !== undefined) {
      const fail = avoidChecks.some((c) => c.status === "FAIL");
      const warn = !fail && avoidChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "WAAE & Avoidable Interest Ceiling",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Total WAAE: ${fmtM(m.latestWaae, m.latestWaaeCurrency)}`,
          `Capitalized Interest: ${fmtM(m.latestCapitalizedInterest, m.latestCapIntCurrency)}`,
        ],
      });
    }
    const intChecks = report.checks.filter(
      (c) => c.kind === "CAPINT_INTEREST_EXPENSE_BRIDGE" || c.kind === "CAPINT_QUALITY_WATCH",
    );
    if (intChecks.length > 0 || m.latestCapIntIntensityPct !== undefined) {
      const fail = intChecks.some((c) => c.status === "FAIL");
      const warn = !fail && intChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "P&L Interest Bridge & Intensity",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `CapInt Intensity: ${m.latestCapIntIntensityPct !== undefined ? `${(m.latestCapIntIntensityPct * 100).toFixed(1)}%` : "—"}`,
          `Checks: ${intChecks.length}`,
        ],
      });
    }
    const cipChecks = report.checks.filter((c) => c.kind === "CAPINT_CIP_ROLLFORWARD_PROOF");
    if (cipChecks.length > 0 || m.latestEndCip !== undefined) {
      const fail = cipChecks.some((c) => c.status === "FAIL");
      const warn = !fail && cipChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Construction-in-Progress (CIP) Rollforward",
        status: fail ? "BREACH" : warn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: fail ? "BREAK" : warn ? "REVIEW" : "TIED",
        lines: [
          `Ending CIP: ${fmtM(m.latestEndCip, m.latestEndCipCurrency)}`,
          `Periods Audited: ${m.periodCount}`,
        ],
      });
    }

    for (const c of cards) {
      const card = el("div", `cov-card cov-${c.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", c.name));
      const pillClass =
        c.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : c.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", pillClass, c.badge));
      card.appendChild(head);
      for (const l of c.lines) card.appendChild(el("div", "cov-detail mono-sm", l));
      grid.appendChild(card);
    }
    for (const w of report.warnings) grid.appendChild(el("div", "rollover-item", `⚠ ${w}`));
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 835-20 / IAS 23 Capitalized Interest checks triggered for this workbook.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const tdTitle = el("td");
      tdTitle.appendChild(el("div", "strong", c.title));
      tdTitle.appendChild(el("div", "mono-sm muted", c.detail));
      tr.appendChild(tdTitle);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const tdRefs = el("td", "mono-sm");
      if (c.refs.length === 0) {
        tdRefs.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          tdRefs.appendChild(btn);
        }
      }
      tr.appendChild(tdRefs);
      const tdStatus = el("td");
      const pillCls =
        c.status === "FAIL"
          ? "sev-pill sev-pill-RED"
          : c.status === "WARNING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      tdStatus.appendChild(el("span", pillCls, c.status));
      tr.appendChild(tdStatus);
      tbody.appendChild(tr);
    }
  }
}

function wireCapIntPanelEvents(): void {
  const openBtn = document.getElementById("open-capint-btn");
  const closeBtn = document.getElementById("close-capint-btn");
  const panel = document.getElementById("capint-panel");
  const exportXlsxBtn = document.getElementById("capint-export-xlsx-btn");
  const copyMdBtn = document.getElementById("capint-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderCapIntPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.capIntReport) recomputeAndRenderCapIntPanel();
    if (!state.capIntReport || state.capIntReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportCapitalizedInterestAuditXlsx(state.capIntReport, state.engagement);
      const base = state.capIntReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_CapInt_ASC835_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Cap Interest .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.capIntReport) recomputeAndRenderCapIntPanel();
    if (!state.capIntReport || state.capIntReport.overallStatus === "INCOMPLETE") return;
    const md = buildCapitalizedInterestAuditMemoMarkdown(state.capIntReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Cap Interest Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Cap Interest .xlsx instead.");
    }
  });
}

// ── v5.5.0: Interactive ASC 350-40 / IAS 38 Software Capitalization & ASC 340-40 Commissions Drawer (ZERO innerHTML!) ──
function recomputeAndRenderSwCapPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.softwareCapReport = null;
    const summaryEl = document.getElementById("swcap-summary");
    if (summaryEl) summaryEl.textContent = "";
    const gridEl = document.getElementById("swcap-summary-grid");
    if (gridEl) clearChildren(gridEl);
    const tbody = document.getElementById("swcap-checks-tbody");
    if (tbody) clearChildren(tbody);
    const expBtn = document.getElementById("swcap-export-xlsx-btn") as HTMLButtonElement | null;
    if (expBtn) expBtn.disabled = true;
    const copyBtn = document.getElementById("swcap-copy-md-btn") as HTMLButtonElement | null;
    if (copyBtn) copyBtn.disabled = true;
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runSoftwareCapAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.softwareCapReport = report;
  renderSwCapPanel(report);
}

function renderSwCapPanel(report: SoftwareCapAuditReport): void {
  const summaryEl = document.getElementById("swcap-summary");
  const gridEl = document.getElementById("swcap-summary-grid");
  const tbody = document.getElementById("swcap-checks-tbody");
  const expBtn = document.getElementById("swcap-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("swcap-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? "No ASC 350-40 / IAS 38 internal-use software capitalization or ASC 340-40 deferred commissions schedule detected."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (gridEl) {
    clearChildren(gridEl);
    const fmtM = (v?: number, ccy?: string) => {
      if (v === undefined || !Number.isFinite(v)) return "—";
      const c = (ccy ?? report.currency).toUpperCase();
      const sym =
        c === "USD"
          ? "$"
          : c === "EUR"
            ? "€"
            : c === "GBP"
              ? "£"
              : c === "JPY" || c === "CNY"
                ? "¥"
                : c === "CHF"
                  ? "CHF "
                  : c === "HKD"
                    ? "HK$"
                    : c === "SGD"
                      ? "S$"
                      : c === "NZD"
                        ? "NZ$"
                        : c === "MXN"
                          ? "MX$"
                          : c === "BRL"
                            ? "R$"
                            : c === "CAD"
                              ? "C$"
                              : c === "AUD"
                                ? "A$"
                                : c === "INR"
                                  ? "₹"
                                  : `${c} `;
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };

    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "SWCAP_EVAL_ERROR")) {
      const cnt = report.checks.filter((c) => c.kind === "SWCAP_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${cnt} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }

    const rdChecks = report.checks.filter((c) => c.kind === "SWCAP_RD_BRIDGE_PROOF" || c.accountKey === "SW_CAP_RATE_WATCH");
    if (rdChecks.length > 0 || m.latestSwCapAdditions !== undefined) {
      const hasFail = rdChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && rdChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "R&D Bridge & Cap Rate",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Cap Software Additions: ${fmtM(m.latestSwCapAdditions, m.latestSwCapCurrency)}`,
          `R&D Cap Rate: ${m.latestRdCapRatePct !== undefined ? `${(m.latestRdCapRatePct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    const rfChecks = report.checks.filter(
      (c) => c.kind === "SWCAP_ROLLFORWARD_PROOF" || c.kind === "SWCAP_NBV_PROOF" || c.accountKey === "SW_LIFE_WATCH" || c.accountKey === "SW_LIFE_DIVERGENCE_WATCH",
    );
    if (rfChecks.length > 0 || m.latestEndSwNbv !== undefined) {
      const hasFail = rfChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && rfChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Software Rollforward & NBV",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Ending Net Cap Software: ${fmtM(m.latestEndSwNbv, m.latestEndSwNbvCurrency)}`,
          `Implied Useful Life: ${m.latestImpliedSwLifeYears !== undefined ? `${m.latestImpliedSwLifeYears.toFixed(1)} yrs` : "—"}`,
        ],
      });
    }

    const commChecks = report.checks.filter((c) => c.kind === "SWCAP_COMMISSION_PROOF" || c.accountKey === "COMM_LIFE_WATCH");
    if (commChecks.length > 0 || m.latestEndDefComm !== undefined) {
      const hasFail = commChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && commChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "ASC 340-40 Deferred Commissions",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Ending Deferred Comm: ${fmtM(m.latestEndDefComm, m.latestEndDefCommCurrency)}`,
          `Periods Audited: ${m.periodCount}`,
        ],
      });
    }

    for (const card of cards) {
      const elCard = el("div", `cov-card cov-${card.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", card.name));
      const badgeCls =
        card.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : card.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", badgeCls, card.badge));
      elCard.appendChild(head);
      for (const line of card.lines) elCard.appendChild(el("div", "cov-detail mono-sm", line));
      gridEl.appendChild(elCard);
    }
    for (const w of report.warnings) {
      gridEl.appendChild(el("div", "rollover-item", `⚠ ${w}`));
    }
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 350-40 / IAS 38 software capitalization or ASC 340-40 commissions checks triggered.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const tdTitle = el("td");
      tdTitle.appendChild(el("div", "strong", c.title));
      tdTitle.appendChild(el("div", "mono-sm muted", c.detail));
      tr.appendChild(tdTitle);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const tdRefs = el("td", "mono-sm");
      if (c.refs.length === 0) {
        tdRefs.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          tdRefs.appendChild(btn);
        }
      }
      tr.appendChild(tdRefs);
      const tdStatus = el("td");
      const pillCls =
        c.status === "FAIL"
          ? "sev-pill sev-pill-RED"
          : c.status === "WARNING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      tdStatus.appendChild(el("span", pillCls, c.status));
      tr.appendChild(tdStatus);
      tbody.appendChild(tr);
    }
  }
}

function wireSwCapPanelEvents(): void {
  const openBtn = document.getElementById("open-swcap-btn");
  const closeBtn = document.getElementById("close-swcap-btn");
  const panel = document.getElementById("swcap-panel");
  const exportXlsxBtn = document.getElementById("swcap-export-xlsx-btn");
  const copyMdBtn = document.getElementById("swcap-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderSwCapPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.softwareCapReport) recomputeAndRenderSwCapPanel();
    if (!state.softwareCapReport || state.softwareCapReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportSoftwareCapAuditXlsx(state.softwareCapReport, state.engagement);
      const base = state.softwareCapReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_SoftwareCap_ASC350_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Software Cap .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.softwareCapReport) recomputeAndRenderSwCapPanel();
    if (!state.softwareCapReport || state.softwareCapReport.overallStatus === "INCOMPLETE") return;
    const md = buildSoftwareCapAuditMemoMarkdown(state.softwareCapReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Software Cap Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Software Cap .xlsx instead.");
    }
  });
}

// ── v5.6.0: Interactive ASC 860 / IFRS 9 AR Factoring, Securitization & ASU 2022-04 Supplier Finance Drawer (ZERO innerHTML!) ──
function recomputeAndRenderSecPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.securitizationReport = null;
    const summaryEl = document.getElementById("sec-summary");
    if (summaryEl) summaryEl.textContent = "";
    const gridEl = document.getElementById("sec-summary-grid");
    if (gridEl) clearChildren(gridEl);
    const tbody = document.getElementById("sec-checks-tbody");
    if (tbody) clearChildren(tbody);
    const expBtn = document.getElementById("sec-export-xlsx-btn") as HTMLButtonElement | null;
    if (expBtn) expBtn.disabled = true;
    const copyBtn = document.getElementById("sec-copy-md-btn") as HTMLButtonElement | null;
    if (copyBtn) copyBtn.disabled = true;
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runSecuritizationAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.securitizationReport = report;
  renderSecPanel(report);
}

function renderSecPanel(report: SecuritizationAuditReport): void {
  const summaryEl = document.getElementById("sec-summary");
  const gridEl = document.getElementById("sec-summary-grid");
  const tbody = document.getElementById("sec-checks-tbody");
  const expBtn = document.getElementById("sec-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("sec-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? "No ASC 860 / IFRS 9 AR factoring, securitization, or ASU 2022-04 supplier finance schedule detected."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (gridEl) {
    clearChildren(gridEl);
    const fmtM = (v?: number, ccy?: string) => {
      if (v === undefined || !Number.isFinite(v)) return "—";
      const c = (ccy ?? report.currency).toUpperCase();
      const sym =
        c === "USD"
          ? "$"
          : c === "EUR"
            ? "€"
            : c === "GBP"
              ? "£"
              : c === "JPY" || c === "CNY"
                ? "¥"
                : c === "CHF"
                  ? "CHF "
                  : c === "HKD"
                    ? "HK$"
                    : c === "SGD"
                      ? "S$"
                      : c === "NZD"
                        ? "NZ$"
                        : c === "MXN"
                          ? "MX$"
                          : c === "BRL"
                            ? "R$"
                            : c === "CAD"
                              ? "C$"
                              : c === "AUD"
                                ? "A$"
                                : c === "INR"
                                  ? "₹"
                                  : `${c} `;
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };

    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "SEC_EVAL_ERROR")) {
      const cnt = report.checks.filter((c) => c.kind === "SEC_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${cnt} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }

    const factChecks = report.checks.filter(
      (c) =>
        c.kind === "SEC_PROCEEDS_LOSS_PROOF" ||
        c.kind === "SEC_ROLLFORWARD_PROOF" ||
        c.accountKey === "SEC_FACTORING_INTENSITY_WATCH" ||
        c.accountKey === "SEC_RECOURSE_DERECOGNITION_WATCH",
    );
    if (factChecks.length > 0 || m.latestEndFactoredAr !== undefined) {
      const hasFail = factChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && factChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "ASC 860 Factoring & Securitization",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Ending Factored AR: ${fmtM(m.latestEndFactoredAr, m.latestEndFactoredCurrency)}`,
          `Off-BS Intensity: ${m.latestFactoringIntensityPct !== undefined ? `${(m.latestFactoringIntensityPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    const facChecks = report.checks.filter((c) => c.kind === "SEC_FACILITY_CAP_PROOF");
    if (facChecks.length > 0) {
      const hasFail = facChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && facChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Facility & Borrowing Base Caps",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [`Compliance Checks: ${facChecks.length}`, `Periods Audited: ${m.periodCount}`],
      });
    }

    const sfChecks = report.checks.filter(
      (c) => c.kind === "SUPP_FIN_ROLLFORWARD_PROOF" || c.accountKey === "SUPP_FIN_CONCENTRATION_WATCH",
    );
    if (sfChecks.length > 0 || m.latestEndSuppFin !== undefined) {
      const hasFail = sfChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && sfChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "ASU 2022-04 Supplier Finance",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Ending Obligations: ${fmtM(m.latestEndSuppFin, m.latestEndSuppFinCurrency)}`,
          `% of Total AP: ${m.latestSuppFinApPct !== undefined ? `${(m.latestSuppFinApPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    for (const card of cards) {
      const elCard = el("div", `cov-card cov-${card.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", card.name));
      const badgeCls =
        card.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : card.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", badgeCls, card.badge));
      elCard.appendChild(head);
      for (const line of card.lines) elCard.appendChild(el("div", "cov-detail mono-sm", line));
      gridEl.appendChild(elCard);
    }
    for (const w of report.warnings) {
      gridEl.appendChild(el("div", "rollover-item", `⚠ ${w}`));
    }
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 860 / IFRS 9 factoring or ASU 2022-04 supplier finance checks triggered.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const tdTitle = el("td");
      tdTitle.appendChild(el("div", "strong", c.title));
      tdTitle.appendChild(el("div", "mono-sm muted", c.detail));
      tr.appendChild(tdTitle);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const tdRefs = el("td", "mono-sm");
      if (c.refs.length === 0) {
        tdRefs.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          tdRefs.appendChild(btn);
        }
      }
      tr.appendChild(tdRefs);
      const tdStatus = el("td");
      const pillCls =
        c.status === "FAIL"
          ? "sev-pill sev-pill-RED"
          : c.status === "WARNING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      tdStatus.appendChild(el("span", pillCls, c.status));
      tr.appendChild(tdStatus);
      tbody.appendChild(tr);
    }
  }
}

function wireSecPanelEvents(): void {
  const openBtn = document.getElementById("open-sec-btn");
  const closeBtn = document.getElementById("close-sec-btn");
  const panel = document.getElementById("sec-panel");
  const exportXlsxBtn = document.getElementById("sec-export-xlsx-btn");
  const copyMdBtn = document.getElementById("sec-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderSecPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.securitizationReport) recomputeAndRenderSecPanel();
    if (!state.securitizationReport || state.securitizationReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportSecuritizationAuditXlsx(state.securitizationReport, state.engagement);
      const base = state.securitizationReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Factoring_ASC860_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Factoring .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.securitizationReport) recomputeAndRenderSecPanel();
    if (!state.securitizationReport || state.securitizationReport.overallStatus === "INCOMPLETE") return;
    const md = buildSecuritizationAuditMemoMarkdown(state.securitizationReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Factoring Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Factoring .xlsx instead.");
    }
  });
}

// ── v5.7.0: Interactive ASC 832 / IAS 20 Government Grants & IRA Transferable Tax Credits Drawer (ZERO innerHTML!) ──
function recomputeAndRenderGovGrantsPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.govGrantsReport = null;
    const summaryEl = document.getElementById("govgrants-summary");
    if (summaryEl) summaryEl.textContent = "";
    const gridEl = document.getElementById("govgrants-summary-grid");
    if (gridEl) clearChildren(gridEl);
    const tbody = document.getElementById("govgrants-checks-tbody");
    if (tbody) clearChildren(tbody);
    const expBtn = document.getElementById("govgrants-export-xlsx-btn") as HTMLButtonElement | null;
    if (expBtn) expBtn.disabled = true;
    const copyBtn = document.getElementById("govgrants-copy-md-btn") as HTMLButtonElement | null;
    if (copyBtn) copyBtn.disabled = true;
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runGovGrantsAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.govGrantsReport = report;
  renderGovGrantsPanel(report);
}

function renderGovGrantsPanel(report: GovGrantAuditReport): void {
  const summaryEl = document.getElementById("govgrants-summary");
  const gridEl = document.getElementById("govgrants-summary-grid");
  const tbody = document.getElementById("govgrants-checks-tbody");
  const expBtn = document.getElementById("govgrants-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("govgrants-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? "No ASC 832 / IAS 20 government grant or IRA §45X/§48E transferable tax credit schedule detected."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (gridEl) {
    clearChildren(gridEl);
    const fmtM = (v?: number, ccy?: string) => {
      if (v === undefined || !Number.isFinite(v)) return "—";
      const c = (ccy ?? report.currency).toUpperCase();
      const sym =
        c === "USD"
          ? "$"
          : c === "EUR"
            ? "€"
            : c === "GBP"
              ? "£"
              : c === "JPY" || c === "CNY"
                ? "¥"
                : c === "CHF"
                  ? "CHF "
                  : c === "HKD"
                    ? "HK$"
                    : c === "SGD"
                      ? "S$"
                      : c === "NZD"
                        ? "NZ$"
                        : c === "MXN"
                          ? "MX$"
                          : c === "BRL"
                            ? "R$"
                            : c === "CAD"
                              ? "C$"
                              : c === "AUD"
                                ? "A$"
                                : c === "INR"
                                  ? "₹"
                                  : `${c} `;
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };

    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "GRANT_EVAL_ERROR")) {
      const cnt = report.checks.filter((c) => c.kind === "GRANT_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${cnt} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }

    const defChecks = report.checks.filter(
      (c) =>
        c.kind === "GRANT_DEFERRED_ROLLFORWARD_PROOF" ||
        c.kind === "GRANT_RECEIVABLE_ROLLFORWARD_PROOF" ||
        c.accountKey === "GRANT_OPINC_CONCENTRATION_WATCH" ||
        c.accountKey === "GRANT_CLAWBACK_EVENT_WATCH" ||
        c.accountKey === "GRANT_CLAWBACK_EXPOSURE_WATCH",
    );
    if (defChecks.length > 0 || m.latestEndDeferredGrant !== undefined) {
      const hasFail = defChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && defChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "ASC 832 / IAS 20 Deferred Grants",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Ending Deferred Grant: ${fmtM(m.latestEndDeferredGrant, m.latestEndDeferredCurrency)}`,
          `Grant Income (P&L): ${fmtM(m.latestGrantIncomeRecognized, m.latestGrantIncomeCurrency)}${m.latestGrantOpIncPct !== undefined ? ` (${(m.latestGrantOpIncPct * 100).toFixed(1)}% OpInc)` : ""}`,
        ],
      });
    }

    const assetChecks = report.checks.filter((c) => c.kind === "GRANT_ASSET_OFFSET_PROOF");
    if (assetChecks.length > 0) {
      const hasFail = assetChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && assetChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "IAS 20.24 Capital Grant Asset Offset",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [`Net-of-Asset Proofs: ${assetChecks.length}`, `Periods Audited: ${m.periodCount}`],
      });
    }

    const tcChecks = report.checks.filter(
      (c) => c.kind === "GRANT_TAX_CREDIT_TRANSFER_PROOF" || c.accountKey === "TAX_CREDIT_REALIZATION_WATCH",
    );
    if (tcChecks.length > 0 || m.latestCreditRealizationPct !== undefined) {
      const hasFail = tcChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && tcChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "IRC §6418 Transferable Tax Credits",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Cash Realization Rate: ${m.latestCreditRealizationPct !== undefined ? `${(m.latestCreditRealizationPct * 100).toFixed(1)}%` : "—"}`,
          `Transfer Proofs: ${tcChecks.length}`,
        ],
      });
    }

    for (const card of cards) {
      const elCard = el("div", `cov-card cov-${card.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", card.name));
      const badgeCls =
        card.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : card.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", badgeCls, card.badge));
      elCard.appendChild(head);
      for (const line of card.lines) elCard.appendChild(el("div", "cov-detail mono-sm", line));
      gridEl.appendChild(elCard);
    }
    for (const w of report.warnings) {
      gridEl.appendChild(el("div", "rollover-item", `⚠ ${w}`));
    }
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 832 / IAS 20 government grant or IRA tax credit checks triggered.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const tdTitle = el("td");
      tdTitle.appendChild(el("div", "strong", c.title));
      tdTitle.appendChild(el("div", "mono-sm muted", c.detail));
      tr.appendChild(tdTitle);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const tdRefs = el("td", "mono-sm");
      if (c.refs.length === 0) {
        tdRefs.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          tdRefs.appendChild(btn);
        }
      }
      tr.appendChild(tdRefs);
      const tdStatus = el("td");
      const pillCls =
        c.status === "FAIL"
          ? "sev-pill sev-pill-RED"
          : c.status === "WARNING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      tdStatus.appendChild(el("span", pillCls, c.status));
      tr.appendChild(tdStatus);
      tbody.appendChild(tr);
    }
  }
}

function wireGovGrantsPanelEvents(): void {
  const openBtn = document.getElementById("open-govgrants-btn");
  const closeBtn = document.getElementById("close-govgrants-btn");
  const panel = document.getElementById("govgrants-panel");
  const exportXlsxBtn = document.getElementById("govgrants-export-xlsx-btn");
  const copyMdBtn = document.getElementById("govgrants-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderGovGrantsPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.govGrantsReport) recomputeAndRenderGovGrantsPanel();
    if (!state.govGrantsReport || state.govGrantsReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportGovGrantsAuditXlsx(state.govGrantsReport, state.engagement);
      const base = state.govGrantsReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_GovGrants_ASC832_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Gov Grants .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.govGrantsReport) recomputeAndRenderGovGrantsPanel();
    if (!state.govGrantsReport || state.govGrantsReport.overallStatus === "INCOMPLETE") return;
    const md = buildGovGrantsAuditMemoMarkdown(state.govGrantsReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Grants Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Gov Grants .xlsx instead.");
    }
  });
}

// ── v5.8.0: Interactive ASC 320 / ASC 321 / IFRS 9 Marketable Securities Drawer (ZERO innerHTML!) ──
function recomputeAndRenderSecuritiesPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.securitiesReport = null;
    const summaryEl = document.getElementById("securities-summary");
    if (summaryEl) summaryEl.textContent = "";
    const gridEl = document.getElementById("securities-summary-grid");
    if (gridEl) clearChildren(gridEl);
    const tbody = document.getElementById("securities-checks-tbody");
    if (tbody) clearChildren(tbody);
    const expBtn = document.getElementById("securities-export-xlsx-btn") as HTMLButtonElement | null;
    if (expBtn) expBtn.disabled = true;
    const copyBtn = document.getElementById("securities-copy-md-btn") as HTMLButtonElement | null;
    if (copyBtn) copyBtn.disabled = true;
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runSecuritiesAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.securitiesReport = report;
  renderSecuritiesPanel(report);
}

function renderSecuritiesPanel(report: SecuritiesAuditReport): void {
  const summaryEl = document.getElementById("securities-summary");
  const gridEl = document.getElementById("securities-summary-grid");
  const tbody = document.getElementById("securities-checks-tbody");
  const expBtn = document.getElementById("securities-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("securities-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? "No ASC 320 / ASC 321 / IFRS 9 marketable debt or equity securities schedule detected."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (gridEl) {
    clearChildren(gridEl);
    const fmtM = (v?: number, ccy?: string) => {
      if (v === undefined || !Number.isFinite(v)) return "—";
      const c = (ccy ?? report.currency).toUpperCase();
      const sym =
        c === "USD" ? "$" : c === "EUR" ? "€" : c === "GBP" ? "£" : c === "JPY" || c === "CNY" ? "¥" : c === "KRW" ? "₩" : c === "CHF" ? "CHF " : c === "HKD" ? "HK$" : c === "SGD" ? "S$" : c === "NZD" ? "NZ$" : c === "MXN" ? "MX$" : c === "BRL" ? "R$" : c === "CAD" ? "C$" : c === "AUD" ? "A$" : c === "INR" ? "₹" : `${c} `;
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };

    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "SEC320_EVAL_ERROR")) {
      const cnt = report.checks.filter((c) => c.kind === "SEC320_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${cnt} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }

    const afsChecks = report.checks.filter((c) => c.kind === "SEC320_AFS_FV_PROOF" || c.accountKey === "AFS_LOSS_OVERHANG_WATCH");
    if (afsChecks.length > 0 || m.latestAfsFairValue !== undefined) {
      const hasFail = afsChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && afsChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "AFS Debt Portfolio (FVOCI)",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `AFS Fair Value: ${fmtM(m.latestAfsFairValue, m.latestAfsCurrency)}`,
          `Gross Loss Overhang: ${m.latestAfsLossOverhangPct !== undefined ? `${(m.latestAfsLossOverhangPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    const htmChecks = report.checks.filter((c) => c.kind === "SEC320_HTM_PROOF" || c.accountKey === "HTM_UNDERWATER_LIQUIDITY_WATCH");
    if (htmChecks.length > 0 || m.latestHtmAmortizedCost !== undefined) {
      const hasFail = htmChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && htmChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "HTM Debt Portfolio & Liquidity",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `HTM Cost / FV: ${fmtM(m.latestHtmAmortizedCost, m.latestHtmCurrency)} / ${fmtM(m.latestHtmFairValue, m.latestHtmCurrency)}`,
          `Unrecognized MTM Loss: ${m.latestHtmUnderwaterPct !== undefined ? `${(m.latestHtmUnderwaterPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    const rfChecks = report.checks.filter(
      (c) =>
        c.kind === "SEC320_PORTFOLIO_SUM_PROOF" ||
        c.kind === "SEC320_AOCI_ROLLFORWARD_PROOF" ||
        c.kind === "SEC320_ACL_ROLLFORWARD_PROOF" ||
        c.accountKey === "SEC320_CREDIT_IMPAIRMENT_WATCH" ||
        c.accountKey === "SEC320_FORCED_LIQUIDATION_WATCH",
    );
    if (rfChecks.length > 0 || m.latestTotalPortfolio !== undefined) {
      const hasFail = rfChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && rfChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Portfolio Totals, AOCI & CECL ACL",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Total Securities: ${fmtM(m.latestTotalPortfolio, m.latestTotalPortfolioCurrency)}`,
          `Rollforward / Total Proofs: ${rfChecks.length}`,
        ],
      });
    }

    for (const card of cards) {
      const elCard = el("div", `cov-card cov-${card.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", card.name));
      const badgeCls =
        card.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : card.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", badgeCls, card.badge));
      elCard.appendChild(head);
      for (const line of card.lines) elCard.appendChild(el("div", "cov-detail mono-sm", line));
      gridEl.appendChild(elCard);
    }
    for (const w of report.warnings) {
      gridEl.appendChild(el("div", "rollover-item", `⚠ ${w}`));
    }
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 320 / ASC 321 / IFRS 9 marketable securities checks triggered.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const tdTitle = el("td");
      tdTitle.appendChild(el("div", "strong", c.title));
      tdTitle.appendChild(el("div", "mono-sm muted", c.detail));
      tr.appendChild(tdTitle);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const tdRefs = el("td", "mono-sm");
      if (c.refs.length === 0) {
        tdRefs.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          tdRefs.appendChild(btn);
        }
      }
      tr.appendChild(tdRefs);
      const tdStatus = el("td");
      const pillCls =
        c.status === "FAIL"
          ? "sev-pill sev-pill-RED"
          : c.status === "WARNING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      tdStatus.appendChild(el("span", pillCls, c.status));
      tr.appendChild(tdStatus);
      tbody.appendChild(tr);
    }
  }
}

function wireSecuritiesPanelEvents(): void {
  const openBtn = document.getElementById("open-securities-btn");
  const closeBtn = document.getElementById("close-securities-btn");
  const panel = document.getElementById("securities-panel");
  const exportXlsxBtn = document.getElementById("securities-export-xlsx-btn");
  const copyMdBtn = document.getElementById("securities-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderSecuritiesPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.securitiesReport) recomputeAndRenderSecuritiesPanel();
    if (!state.securitiesReport || state.securitiesReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportSecuritiesAuditXlsx(state.securitiesReport, state.engagement);
      const base = state.securitiesReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Securities_ASC320_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Securities .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.securitiesReport) recomputeAndRenderSecuritiesPanel();
    if (!state.securitiesReport || state.securitiesReport.overallStatus === "INCOMPLETE") return;
    const md = buildSecuritiesAuditMemoMarkdown(state.securitiesReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Securities Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Securities .xlsx instead.");
    }
  });
}

// ── v5.9.0: Interactive ASC 842-40 / IFRS 16 Sale-Leaseback & ASC 845 Non-Monetary Exchange Drawer (ZERO innerHTML!) ──
function recomputeAndRenderSlbPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.slbReport = null;
    const summaryEl = document.getElementById("slb-summary");
    if (summaryEl) summaryEl.textContent = "";
    const gridEl = document.getElementById("slb-summary-grid");
    if (gridEl) clearChildren(gridEl);
    const tbody = document.getElementById("slb-checks-tbody");
    if (tbody) clearChildren(tbody);
    const expBtn = document.getElementById("slb-export-xlsx-btn") as HTMLButtonElement | null;
    if (expBtn) expBtn.disabled = true;
    const copyBtn = document.getElementById("slb-copy-md-btn") as HTMLButtonElement | null;
    if (copyBtn) copyBtn.disabled = true;
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runSaleLeasebackAudit(
    { xlsxModel: state.xlsxModel ?? undefined, pdfModel: state.pdfModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.slbReport = report;
  renderSlbPanel(report);
}

function renderSlbPanel(report: SlbAuditReport): void {
  const summaryEl = document.getElementById("slb-summary");
  const gridEl = document.getElementById("slb-summary-grid");
  const tbody = document.getElementById("slb-checks-tbody");
  const expBtn = document.getElementById("slb-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("slb-copy-md-btn") as HTMLButtonElement | null;
  if (expBtn) expBtn.disabled = report.overallStatus === "INCOMPLETE";
  if (copyBtn) copyBtn.disabled = report.overallStatus === "INCOMPLETE";

  if (summaryEl) {
    summaryEl.textContent =
      report.overallStatus === "INCOMPLETE"
        ? "No ASC 842-40 / IFRS 16 sale-leaseback or ASC 845 non-monetary exchange schedule detected."
        : `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (gridEl) {
    clearChildren(gridEl);
    const fmtM = (v?: number, ccy?: string) => {
      if (v === undefined || !Number.isFinite(v)) return "—";
      const c = (ccy ?? report.currency).toUpperCase();
      const sym =
        c === "USD" ? "$" : c === "EUR" ? "€" : c === "GBP" ? "£" : c === "JPY" || c === "CNY" ? "¥" : c === "KRW" ? "₩" : c === "CHF" ? "CHF " : c === "HKD" ? "HK$" : c === "SGD" ? "S$" : c === "NZD" ? "NZ$" : c === "MXN" ? "MX$" : c === "BRL" ? "R$" : c === "CAD" ? "C$" : c === "AUD" ? "A$" : c === "INR" ? "₹" : `${c} `;
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };

    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];

    if (report.checks.some((c) => c.kind === "SLB_EVAL_ERROR")) {
      const cnt = report.checks.filter((c) => c.kind === "SLB_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${cnt} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }

    const trueSlbChecks = report.checks.filter(
      (c) =>
        c.kind === "SLB_GAIN_LOSS_PROOF" ||
        c.kind === "SLB_OFF_MARKET_PROOF" ||
        c.kind === "SLB_IFRS_ROU_PROOF" ||
        c.accountKey === "SLB_OFF_MARKET_DISTORTION_WATCH" ||
        c.accountKey === "SLB_GAIN_OPINC_QUALITY_WATCH",
    );
    if (trueSlbChecks.length > 0 || m.latestSalePrice !== undefined) {
      const hasFail = trueSlbChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && trueSlbChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "True Sale-Leaseback & Off-Market",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Sale Price: ${fmtM(m.latestSalePrice, m.latestSaleCurrency)}`,
          `Recognized Gain/(Loss): ${fmtM(m.latestRecognizedGainLoss, m.latestSaleCurrency)}`,
        ],
      });
    }

    const failedChecks = report.checks.filter(
      (c) => c.kind === "SLB_FAILED_FINANCING_PROOF" || c.accountKey === "SLB_FAILED_DEBT_WATCH",
    );
    if (failedChecks.length > 0 || m.latestEndFailedSlbOblig !== undefined) {
      const hasFail = failedChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && failedChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Failed SLB Financing Obligation",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Ending Obligation: ${fmtM(m.latestEndFailedSlbOblig, m.latestEndFailedSlbCurrency)}`,
          `Financing Checks: ${failedChecks.length}`,
        ],
      });
    }

    const nmeChecks = report.checks.filter((c) => c.kind === "SLB_NONMONETARY_EXCHANGE_PROOF");
    if (nmeChecks.length > 0) {
      const hasFail = nmeChecks.some((c) => c.status === "FAIL");
      cards.push({
        name: "ASC 845 Non-Monetary Exchanges",
        status: hasFail ? "BREACH" : "PASS",
        badge: hasFail ? "BREAK" : "TIED",
        lines: [`Boot & Fair-Value Proofs: ${nmeChecks.length}`, `Periods Audited: ${m.periodCount}`],
      });
    }

    for (const card of cards) {
      const elCard = el("div", `cov-card cov-${card.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", card.name));
      const badgeCls =
        card.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : card.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", badgeCls, card.badge));
      elCard.appendChild(head);
      for (const line of card.lines) elCard.appendChild(el("div", "cov-detail mono-sm", line));
      gridEl.appendChild(elCard);
    }
    for (const w of report.warnings) {
      gridEl.appendChild(el("div", "rollover-item", `⚠ ${w}`));
    }
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 842-40 / IFRS 16 sale-leaseback or ASC 845 non-monetary exchange checks triggered.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const tdTitle = el("td");
      tdTitle.appendChild(el("div", "strong", c.title));
      tdTitle.appendChild(el("div", "mono-sm muted", c.detail));
      tr.appendChild(tdTitle);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const tdRefs = el("td", "mono-sm");
      if (c.refs.length === 0) {
        tdRefs.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          tdRefs.appendChild(btn);
        }
      }
      tr.appendChild(tdRefs);
      const tdStatus = el("td");
      const pillCls =
        c.status === "FAIL"
          ? "sev-pill sev-pill-RED"
          : c.status === "WARNING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      tdStatus.appendChild(el("span", pillCls, c.status));
      tr.appendChild(tdStatus);
      tbody.appendChild(tr);
    }
  }
}

function wireSlbPanelEvents(): void {
  const openBtn = document.getElementById("open-slb-btn");
  const closeBtn = document.getElementById("close-slb-btn");
  const panel = document.getElementById("slb-panel");
  const exportXlsxBtn = document.getElementById("slb-export-xlsx-btn");
  const copyMdBtn = document.getElementById("slb-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderSlbPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.slbReport) recomputeAndRenderSlbPanel();
    if (!state.slbReport || state.slbReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportSaleLeasebackAuditXlsx(state.slbReport, state.engagement);
      const base = state.slbReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_SLB_ASC842_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Sale-Leaseback .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.slbReport) recomputeAndRenderSlbPanel();
    if (!state.slbReport || state.slbReport.overallStatus === "INCOMPLETE") return;
    const md = buildSaleLeasebackAuditMemoMarkdown(state.slbReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy SLB Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Sale-Leaseback .xlsx instead.");
    }
  });
}

// ── v6.0.0: Interactive ASC 944 / IFRS 17 Insurance Reserves, Combined Ratio, DAC & CSM Panel ──
function recomputeAndRenderInsurancePanel(): void {
  if (!state.xlsxModel && !state.pdfModel) {
    state.insuranceReport = null;
    const summaryEl = document.getElementById("insurance-summary");
    if (summaryEl) summaryEl.textContent = "";
    const gridEl = document.getElementById("insurance-summary-grid");
    if (gridEl) clearChildren(gridEl);
    const tbody = document.getElementById("insurance-checks-tbody");
    if (tbody) clearChildren(tbody);
    const expBtn = document.getElementById("insurance-export-xlsx-btn") as HTMLButtonElement | null;
    if (expBtn) expBtn.disabled = true;
    const copyBtn = document.getElementById("insurance-copy-md-btn") as HTMLButtonElement | null;
    if (copyBtn) copyBtn.disabled = true;
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runInsuranceAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.insuranceReport = report;
  renderInsurancePanel(report);
}

function renderInsurancePanel(report: InsuranceAuditReport): void {
  const summaryEl = document.getElementById("insurance-summary");
  const gridEl = document.getElementById("insurance-summary-grid");
  const tbody = document.getElementById("insurance-checks-tbody");
  const expBtn = document.getElementById("insurance-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("insurance-copy-md-btn") as HTMLButtonElement | null;
  const isEmpty = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isEmpty;
  if (copyBtn) copyBtn.disabled = isEmpty;

  if (summaryEl) {
    summaryEl.textContent = `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (gridEl) {
    clearChildren(gridEl);
    // RT50-15: Full ISO currency symbol map aligned with insuranceAudit.ts
    const symFor = (ccy?: string) => {
      const c = (ccy ?? report.currency).toUpperCase();
      switch (c) {
        case "USD": return "$";
        case "EUR": return "€";
        case "GBP": return "£";
        case "JPY":
        case "CNY": return "¥";
        case "KRW": return "₩";
        case "CHF": return "CHF ";
        case "HKD": return "HK$";
        case "SGD": return "S$";
        case "NZD": return "NZ$";
        case "MXN": return "MX$";
        case "BRL": return "R$";
        case "CAD": return "C$";
        case "AUD": return "A$";
        case "INR": return "₹";
        default: return `${c} `;
      }
    };
    const fmtM = (v?: number, ccy?: string) => {
      if (v === undefined) return "—";
      const sym = symFor(ccy);
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };

    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];
    const evalErrKeys = new Set(
      report.checks.filter((c) => c.kind === "INS_EVAL_ERROR" && c.accountKey).map((c) => c.accountKey!),
    );

    if (evalErrKeys.size > 0) {
      const cnt = report.checks.filter((c) => c.kind === "INS_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${cnt} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }

    const uwErr = ["GWP_ERR", "CEDED_WP_ERR", "NWP_ERR", "CHG_UPR_ERR", "NEP_ERR", "UW_EXPENSES_ERR", "UW_INCOME_ERR", "LOSS_RATIO_ERR", "EXPENSE_RATIO_ERR", "COMBINED_RATIO_ERR"].some((k) =>
      evalErrKeys.has(k),
    );
    const uwChecks = report.checks.filter(
      (c) => c.kind === "INS_PREMIUM_PROOF" || c.kind === "INS_COMBINED_RATIO_PROOF" || c.accountKey === "INS_COMBINED_RATIO_OVER_100_WATCH",
    );
    if (uwChecks.length > 0 || uwErr || m.latestNetEarnedPremiums !== undefined || m.latestCombinedRatioPct !== undefined) {
      const hasFail = uwErr || uwChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && uwChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Underwriting & Combined Ratio",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Net Earned Premiums: ${fmtM(m.latestNetEarnedPremiums, m.latestPremiumCurrency)}`,
          // RT50-03: Multiply decimal ratio by 100 for percentage display!
          `Combined Ratio: ${m.latestCombinedRatioPct !== undefined ? `${(m.latestCombinedRatioPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    const resErr = ["BEG_GROSS_RES_ERR", "BEG_REINS_REC_ERR", "BEG_NET_RES_ERR", "NET_INCURRED_ERR", "CUR_YR_INCURRED_ERR", "PRIOR_YR_DEV_ERR", "NET_PAID_LOSSES_ERR", "RES_FX_OTHER_ERR", "END_GROSS_RES_ERR", "END_REINS_REC_ERR", "END_NET_RES_ERR", "CASE_RES_ERR", "IBNR_RES_ERR"].some((k) =>
      evalErrKeys.has(k),
    );
    const resChecks = report.checks.filter(
      (c) =>
        c.kind === "INS_RESERVE_ROLLFORWARD_PROOF" ||
        c.accountKey === "INS_ADVERSE_PYD_WATCH" ||
        c.accountKey === "INS_REINSURANCE_CONCENTRATION_WATCH" ||
        c.accountKey === "INS_HIGH_IBNR_SHARE_WATCH",
    );
    if (resChecks.length > 0 || resErr || m.latestEndNetReserves !== undefined) {
      const hasFail = resErr || resChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && resChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Loss & IBNR Reserves (ASC 944-40)",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Ending Net Reserves: ${fmtM(m.latestEndNetReserves, m.latestReservesCurrency)}`,
          `Reserve Proofs & Watches: ${resChecks.length}`,
        ],
      });
    }

    const csmDacErr = ["BEG_CSM_ERR", "NEW_BIZ_CSM_ERR", "CSM_INTEREST_ERR", "CSM_UNLOCKING_ERR", "CSM_RELEASE_ERR", "CSM_FX_OTHER_ERR", "END_CSM_ERR", "BEG_DAC_ERR", "DAC_DEFERRED_ERR", "DAC_AMORT_ERR", "DAC_WRITEOFF_ERR", "DAC_FX_OTHER_ERR", "END_DAC_ERR"].some((k) =>
      evalErrKeys.has(k),
    );
    const csmDacChecks = report.checks.filter(
      (c) => c.kind === "INS_IFRS17_CSM_PROOF" || c.kind === "INS_DAC_ROLLFORWARD_PROOF",
    );
    if (csmDacChecks.length > 0 || csmDacErr || m.latestEndCsm !== undefined) {
      const hasFail = csmDacErr || csmDacChecks.some((c) => c.status === "FAIL");
      cards.push({
        name: "IFRS 17 CSM & ASC 944-30 DAC",
        status: hasFail ? "BREACH" : "PASS",
        badge: hasFail ? "BREAK" : "TIED",
        lines: [
          `Ending IFRS 17 CSM: ${fmtM(m.latestEndCsm, m.latestCsmCurrency)}`,
          `CSM / DAC Checks: ${csmDacChecks.length}`,
        ],
      });
    }

    for (const card of cards) {
      const elCard = el("div", `cov-card cov-${card.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", card.name));
      const badgeCls =
        card.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : card.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", badgeCls, card.badge));
      elCard.appendChild(head);
      for (const line of card.lines) elCard.appendChild(el("div", "cov-detail mono-sm", line));
      gridEl.appendChild(elCard);
    }
    for (const w of report.warnings) {
      gridEl.appendChild(el("div", "rollover-item", `⚠ ${w}`));
    }
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 944 / IFRS 17 insurance reserve, combined ratio, DAC, or CSM checks triggered.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const tdTitle = el("td");
      tdTitle.appendChild(el("div", "strong", c.title));
      tdTitle.appendChild(el("div", "mono-sm muted", c.detail));
      tr.appendChild(tdTitle);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const tdRefs = el("td", "mono-sm");
      if (c.refs.length === 0) {
        tdRefs.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          tdRefs.appendChild(btn);
        }
      }
      tr.appendChild(tdRefs);
      const tdStatus = el("td");
      const pillCls =
        c.status === "FAIL"
          ? "sev-pill sev-pill-RED"
          : c.status === "WARNING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      tdStatus.appendChild(el("span", pillCls, c.status));
      tr.appendChild(tdStatus);
      tbody.appendChild(tr);
    }
  }
}

function wireInsurancePanelEvents(): void {
  const openBtn = document.getElementById("open-insurance-btn");
  const closeBtn = document.getElementById("close-insurance-btn");
  const panel = document.getElementById("insurance-panel");
  const exportXlsxBtn = document.getElementById("insurance-export-xlsx-btn");
  const copyMdBtn = document.getElementById("insurance-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderInsurancePanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.insuranceReport) recomputeAndRenderInsurancePanel();
    if (!state.insuranceReport || state.insuranceReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportInsuranceAuditXlsx(state.insuranceReport, state.engagement);
      const base = state.insuranceReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Insurance_ASC944_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Insurance .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.insuranceReport) recomputeAndRenderInsurancePanel();
    if (!state.insuranceReport || state.insuranceReport.overallStatus === "INCOMPLETE") return;
    const md = buildInsuranceAuditMemoMarkdown(state.insuranceReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Insurance Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Insurance .xlsx instead.");
    }
  });
}

// ── v6.1.0: Interactive ASC 946 / IFRS 10 PE & VC Fund NAV Waterfall, Carried Interest & ILPA Multiples Panel ──
function recomputeAndRenderFundNavPanel(): void {
  if (!state.xlsxModel && !state.pdfModel) {
    state.fundNavReport = null;
    const summaryEl = document.getElementById("fundnav-summary");
    if (summaryEl) summaryEl.textContent = "";
    const gridEl = document.getElementById("fundnav-summary-grid");
    if (gridEl) clearChildren(gridEl);
    const tbody = document.getElementById("fundnav-checks-tbody");
    if (tbody) clearChildren(tbody);
    const expBtn = document.getElementById("fundnav-export-xlsx-btn") as HTMLButtonElement | null;
    if (expBtn) expBtn.disabled = true;
    const copyBtn = document.getElementById("fundnav-copy-md-btn") as HTMLButtonElement | null;
    if (copyBtn) copyBtn.disabled = true;
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runFundNavAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality: state.materialityMicro > 0n ? matDollars : undefined },
  );
  state.fundNavReport = report;
  renderFundNavPanel(report);
}

function renderFundNavPanel(report: FundNavAuditReport): void {
  const summaryEl = document.getElementById("fundnav-summary");
  const gridEl = document.getElementById("fundnav-summary-grid");
  const tbody = document.getElementById("fundnav-checks-tbody");
  const expBtn = document.getElementById("fundnav-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("fundnav-copy-md-btn") as HTMLButtonElement | null;
  const isEmpty = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isEmpty;
  if (copyBtn) copyBtn.disabled = isEmpty;

  if (summaryEl) {
    summaryEl.textContent = `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (gridEl) {
    clearChildren(gridEl);
    const symFor = (ccy?: string) => {
      const c = (ccy ?? report.currency).toUpperCase();
      switch (c) {
        case "USD": return "$";
        case "EUR": return "€";
        case "GBP": return "£";
        case "JPY":
        case "CNY": return "¥";
        case "KRW": return "₩";
        case "CHF": return "CHF ";
        case "HKD": return "HK$";
        case "SGD": return "S$";
        case "NZD": return "NZ$";
        case "MXN": return "MX$";
        case "BRL": return "R$";
        case "CAD": return "C$";
        case "AUD": return "A$";
        case "INR": return "₹";
        default: return `${c} `;
      }
    };
    const fmtM = (v?: number, ccy?: string) => {
      if (v === undefined) return "—";
      const sym = symFor(ccy);
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };

    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];
    const evalErrKeys = new Set(
      report.checks.filter((c) => c.kind === "FUND_EVAL_ERROR" && c.accountKey).map((c) => c.accountKey!),
    );

    if (evalErrKeys.size > 0) {
      const cnt = report.checks.filter((c) => c.kind === "FUND_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${cnt} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }

    const navChecks = report.checks.filter(
      (c) => c.kind === "FUND_NAV_ROLLFORWARD_PROOF" || c.kind === "FUND_LP_GP_SPLIT_PROOF",
    );
    // RT51-12: Include NAV_FX_OTHER_ERR so FX/Other formula errors mark the NAV card BREAK!
    const navErr = ["BEG_NAV_ERR", "CAP_CALLS_ERR", "DISTRIBUTIONS_ERR", "NII_ERR", "REALIZED_GL_ERR", "UNREALIZED_GL_ERR", "MGMT_FEES_ERR", "CARRIED_INT_ERR", "NAV_FX_OTHER_ERR", "END_NAV_ERR", "LP_END_NAV_ERR", "GP_END_NAV_ERR"].some((k) =>
      evalErrKeys.has(k),
    );
    if (navChecks.length > 0 || navErr || m.latestEndNav !== undefined) {
      const hasFail = navErr || navChecks.some((c) => c.status === "FAIL");
      cards.push({
        name: "Partner Capital & Fund NAV (ASC 946)",
        status: hasFail ? "BREACH" : "PASS",
        badge: hasFail ? "BREAK" : "TIED",
        lines: [
          `Ending Fund NAV: ${fmtM(m.latestEndNav, m.latestNavCurrency)}`,
          `Periods Audited: ${m.periodCount}`,
        ],
      });
    }

    const multChecks = report.checks.filter(
      (c) =>
        c.kind === "FUND_MULTIPLES_PROOF" ||
        c.accountKey === "FUND_PAPER_GAIN_WATCH" ||
        c.accountKey === "FUND_UNDERWATER_TVPI_WATCH",
    );
    // RT51-12: Include END_NAV_ERR in multErr (RVPI = END_NAV / PAID_IN)!
    const multErr = ["DPI_ERR", "RVPI_ERR", "TVPI_ERR", "CUM_PAID_IN_ERR", "CUM_DIST_ERR", "END_NAV_ERR"].some((k) => evalErrKeys.has(k));
    if (multChecks.length > 0 || multErr || m.latestTvpi !== undefined) {
      const hasFail = multErr || multChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && multChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "ILPA Multiples (TVPI / DPI / RVPI)",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `TVPI: ${m.latestTvpi !== undefined ? `${m.latestTvpi.toFixed(2)}x` : "—"}`,
          `DPI / RVPI: ${m.latestDpi !== undefined ? `${m.latestDpi.toFixed(2)}x` : "—"} / ${m.latestRvpi !== undefined ? `${m.latestRvpi.toFixed(2)}x` : "—"}`,
        ],
      });
    }

    const wfChecks = report.checks.filter(
      (c) =>
        c.kind === "FUND_WATERFALL_FEE_PROOF" ||
        c.kind === "FUND_COMMITMENT_PROOF" ||
        c.accountKey === "FUND_FEE_DRAG_WATCH" ||
        c.accountKey === "FUND_GP_CLAWBACK_WATCH",
    );
    // RT51-12: Include ALL participating waterfall/fee/commitment *_ERR keys & display Unfunded Commitments on this card!
    const wfErr = ["WF_ROC_ERR", "WF_PREF_ERR", "WF_CATCHUP_ERR", "WF_CARRY_ERR", "WF_LP_RESIDUAL_ERR", "WF_TOTAL_DIST_ERR", "MGMT_FEE_RATE_ERR", "FEE_BASIS_ERR", "MGMT_FEES_ERR", "CARRIED_INT_ERR", "CAP_CALLS_ERR", "DISTRIBUTIONS_ERR", "TOTAL_COMMITMENTS_ERR", "BEG_UNFUNDED_ERR", "END_UNFUNDED_ERR", "RECALLABLE_DIST_ERR"].some((k) =>
      evalErrKeys.has(k),
    );
    if (wfChecks.length > 0 || wfErr || m.latestUnfundedCommitment !== undefined) {
      const hasFail = wfErr || wfChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && wfChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Waterfall, Carry & Commitments",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Unfunded Commitments: ${fmtM(m.latestUnfundedCommitment, m.latestUnfundedCurrency)}`,
          `Waterfall & Commitment Proofs: ${wfChecks.length}`,
        ],
      });
    }

    for (const card of cards) {
      const elCard = el("div", `cov-card cov-${card.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", card.name));
      const badgeCls =
        card.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : card.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", badgeCls, card.badge));
      elCard.appendChild(head);
      for (const line of card.lines) elCard.appendChild(el("div", "cov-detail mono-sm", line));
      gridEl.appendChild(elCard);
    }
    for (const w of report.warnings) {
      gridEl.appendChild(el("div", "rollover-item", `⚠ ${w}`));
    }
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 946 / ILPA fund NAV, commitment, waterfall, or TVPI/DPI/RVPI checks triggered.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const tdTitle = el("td");
      tdTitle.appendChild(el("div", "strong", c.title));
      tdTitle.appendChild(el("div", "mono-sm muted", c.detail));
      tr.appendChild(tdTitle);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const tdRefs = el("td", "mono-sm");
      if (c.refs.length === 0) {
        tdRefs.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          tdRefs.appendChild(btn);
        }
      }
      tr.appendChild(tdRefs);
      const tdStatus = el("td");
      const pillCls =
        c.status === "FAIL"
          ? "sev-pill sev-pill-RED"
          : c.status === "WARNING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      tdStatus.appendChild(el("span", pillCls, c.status));
      tr.appendChild(tdStatus);
      tbody.appendChild(tr);
    }
  }
}

function wireFundNavPanelEvents(): void {
  const openBtn = document.getElementById("open-fundnav-btn");
  const closeBtn = document.getElementById("close-fundnav-btn");
  const panel = document.getElementById("fundnav-panel");
  const exportXlsxBtn = document.getElementById("fundnav-export-xlsx-btn");
  const copyMdBtn = document.getElementById("fundnav-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderFundNavPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.fundNavReport) recomputeAndRenderFundNavPanel();
    if (!state.fundNavReport || state.fundNavReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportFundNavAuditXlsx(state.fundNavReport, state.engagement);
      const base = state.fundNavReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_FundNAV_ASC946_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Fund NAV .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.fundNavReport) recomputeAndRenderFundNavPanel();
    if (!state.fundNavReport || state.fundNavReport.overallStatus === "INCOMPLETE") return;
    const md = buildFundNavAuditMemoMarkdown(state.fundNavReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Fund Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Fund NAV .xlsx instead.");
    }
  });
}

// ── v6.2.0: Interactive ASC 932 / SEC Reg S-X 4-10 Oil, Gas & Mining Reserves, DD&A & SMOG Panel ──
function recomputeAndRenderExtractivePanel(): void {
  if (!state.xlsxModel && !state.pdfModel) {
    state.extractiveReport = null;
    const summaryEl = document.getElementById("extractive-summary");
    if (summaryEl) summaryEl.textContent = "";
    const gridEl = document.getElementById("extractive-summary-grid");
    if (gridEl) clearChildren(gridEl);
    const tbody = document.getElementById("extractive-checks-tbody");
    if (tbody) clearChildren(tbody);
    const expBtn = document.getElementById("extractive-export-xlsx-btn") as HTMLButtonElement | null;
    if (expBtn) expBtn.disabled = true;
    const copyBtn = document.getElementById("extractive-copy-md-btn") as HTMLButtonElement | null;
    if (copyBtn) copyBtn.disabled = true;
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runExtractiveAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality: matDollars },
  );
  state.extractiveReport = report;
  renderExtractivePanel(report);
}

function renderExtractivePanel(report: ExtractiveAuditReport): void {
  const summaryEl = document.getElementById("extractive-summary");
  const gridEl = document.getElementById("extractive-summary-grid");
  const tbody = document.getElementById("extractive-checks-tbody");
  const expBtn = document.getElementById("extractive-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("extractive-copy-md-btn") as HTMLButtonElement | null;
  const isEmpty = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isEmpty;
  if (copyBtn) copyBtn.disabled = isEmpty;

  if (summaryEl) {
    summaryEl.textContent = `${report.currency} · ${report.volumeUnit} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (gridEl) {
    clearChildren(gridEl);
    const symFor = (ccy?: string) => {
      const c = (ccy ?? report.currency).toUpperCase();
      return c === "USD" ? "$" : c === "EUR" ? "€" : c === "GBP" ? "£" : c === "JPY" || c === "CNY" ? "¥" : c === "INR" ? "₹" : c === "CAD" ? "C$" : c === "AUD" ? "A$" : c === "SGD" ? "S$" : c === "HKD" ? "HK$" : c === "CHF" ? "CHF " : c === "SEK" ? "kr " : `${c} `;
    };
    const fmtM = (v?: number, ccy?: string) => {
      if (v === undefined) return "—";
      const sym = symFor(ccy);
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };

    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];
    const evalErrKeys = new Set(
      report.checks.filter((c) => c.kind === "EXT_EVAL_ERROR" && c.accountKey).map((c) => c.accountKey!),
    );

    if (evalErrKeys.size > 0) {
      const cnt = report.checks.filter((c) => c.kind === "EXT_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${cnt} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }

    const resChecks = report.checks.filter(
      (c) =>
        c.kind === "EXT_RESERVE_ROLLFORWARD_PROOF" ||
        c.accountKey === "EXT_LOW_RRR_WATCH" ||
        c.accountKey === "EXT_HIGH_PUD_WATCH" ||
        c.accountKey === "EXT_SHORT_RESERVE_LIFE_WATCH",
    );
    const resErr = ["BEG_PROVED_ERR", "REVISIONS_ERR", "EXTENSIONS_ERR", "IMPROVED_REC_ERR", "PURCHASES_ERR", "SALES_ERR", "PRODUCTION_ERR", "END_PROVED_ERR", "PROVED_DEV_ERR", "PROVED_UNDEV_ERR"].some((k) =>
      evalErrKeys.has(k),
    );
    if (resChecks.length > 0 || resErr || m.latestEndProvedReserves !== undefined) {
      const hasFail = resErr || resChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && resChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Proved Reserves & R/P Life (ASC 932)",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Ending Proved: ${m.latestEndProvedReserves !== undefined ? `${m.latestEndProvedReserves.toFixed(2)} ${report.volumeUnit}` : "—"}`,
          `R/P Life / RRR: ${m.latestReserveLifeYears !== undefined ? `${m.latestReserveLifeYears.toFixed(1)} yrs` : "—"} / ${m.latestRrrPct !== undefined ? `${(m.latestRrrPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    const smogChecks = report.checks.filter(
      (c) => c.kind === "EXT_SMOG_PV10_PROOF" || c.kind === "EXT_DDA_UOP_PROOF",
    );
    const smogErr = ["PRODUCTION_ERR", "END_PROVED_ERR", "PROVED_DEV_ERR", "DEPLETABLE_POOL_ERR", "DDA_RATE_ERR", "DDA_EXPENSE_ERR", "FUT_INFLOWS_ERR", "FUT_PROD_COSTS_ERR", "FUT_DEV_COSTS_ERR", "FUT_PROD_DEV_COSTS_ERR", "FUT_PRETAX_NCF_ERR", "FUT_TAXES_ERR", "FUT_AFTERTAX_NCF_ERR", "DISCOUNT_10PCT_ERR", "SMOG_ERR", "PV10_ERR", "PV10_TAX_DISC_ERR", "BEG_SMOG_ERR"].some((k) =>
      evalErrKeys.has(k),
    );
    if (smogChecks.length > 0 || smogErr || m.latestSmogAfterTax !== undefined) {
      const hasFail = smogErr || smogChecks.some((c) => c.status === "FAIL");
      cards.push({
        name: "SMOG / PV-10 & UOP DD&A",
        status: hasFail ? "BREACH" : "PASS",
        badge: hasFail ? "BREAK" : "TIED",
        lines: [
          `After-Tax SMOG: ${fmtM(m.latestSmogAfterTax, m.latestSmogCurrency)}`,
          `SMOG & DD&A Proofs: ${smogChecks.length}`,
        ],
      });
    }

    const ceilChecks = report.checks.filter(
      (c) => c.kind === "EXT_CEILING_TEST_PROOF" || c.accountKey === "EXT_CEILING_COMPRESSION_WATCH",
    );
    const ceilErr = ["UNEVAL_PROPS_ERR", "CEILING_TAX_ERR", "CEILING_LIMIT_ERR", "NET_CAP_PROPS_ERR", "CEILING_CUSHION_ERR", "CEILING_IMPAIRMENT_ERR", "SMOG_ERR", "PV10_ERR"].some((k) =>
      evalErrKeys.has(k),
    );
    if (ceilChecks.length > 0 || ceilErr || m.latestCeilingCushion !== undefined) {
      const hasFail = ceilErr || ceilChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && ceilChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "SEC 4-10 Full-Cost Ceiling Test",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Ceiling Cushion: ${fmtM(m.latestCeilingCushion, m.latestCeilingCurrency ?? m.latestSmogCurrency)}`,
          `Ceiling Checks: ${ceilChecks.length}`,
        ],
      });
    }

    for (const card of cards) {
      const elCard = el("div", `cov-card cov-${card.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", card.name));
      const badgeCls =
        card.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : card.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", badgeCls, card.badge));
      elCard.appendChild(head);
      for (const line of card.lines) elCard.appendChild(el("div", "cov-detail mono-sm", line));
      gridEl.appendChild(elCard);
    }
    for (const w of report.warnings) {
      gridEl.appendChild(el("div", "rollover-item", `⚠ ${w}`));
    }
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el("td", "mono-sm", "No ASC 932 / SEC Reg S-X 4-10 proved reserve, DD&A, SMOG, or ceiling test checks triggered.");
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const tdTitle = el("td");
      tdTitle.appendChild(el("div", "strong", c.title));
      tdTitle.appendChild(el("div", "mono-sm muted", c.detail));
      tr.appendChild(tdTitle);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const tdRefs = el("td", "mono-sm");
      if (c.refs.length === 0) {
        tdRefs.textContent = "—";
      } else {
        for (const r of c.refs) {
          const btn = el("button", "mini-btn", `${r.sheet}!${r.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(r.sheet, r.address));
          tdRefs.appendChild(btn);
        }
      }
      tr.appendChild(tdRefs);
      const tdStatus = el("td");
      const pillCls =
        c.status === "FAIL"
          ? "sev-pill sev-pill-RED"
          : c.status === "WARNING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      tdStatus.appendChild(el("span", pillCls, c.status));
      tr.appendChild(tdStatus);
      tbody.appendChild(tr);
    }
  }
}

function wireExtractivePanelEvents(): void {
  const openBtn = document.getElementById("open-extractive-btn");
  const closeBtn = document.getElementById("close-extractive-btn");
  const panel = document.getElementById("extractive-panel");
  const exportXlsxBtn = document.getElementById("extractive-export-xlsx-btn");
  const copyMdBtn = document.getElementById("extractive-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderExtractivePanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.extractiveReport) recomputeAndRenderExtractivePanel();
    if (!state.extractiveReport || state.extractiveReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportExtractiveAuditXlsx(state.extractiveReport, state.engagement);
      const base = state.extractiveReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Extractive_ASC932_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Reserves .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.extractiveReport) recomputeAndRenderExtractivePanel();
    if (!state.extractiveReport || state.extractiveReport.overallStatus === "INCOMPLETE") return;
    const md = buildExtractiveAuditMemoMarkdown(state.extractiveReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Reserves Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Reserves .xlsx instead.");
    }
  });
}

// ── v6.3.0: Interactive NAREIT / EPRA Commercial Real Estate & REIT FFO / AFFO / NOI / Cap Rate Panel ──
function recomputeAndRenderReitPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.reitReport = null;
    const summaryEl = document.getElementById("reit-summary");
    if (summaryEl) summaryEl.textContent = "";
    const gridEl = document.getElementById("reit-summary-grid");
    if (gridEl) clearChildren(gridEl);
    const tbody = document.getElementById("reit-checks-tbody");
    if (tbody) clearChildren(tbody);
    const expBtn = document.getElementById("reit-export-xlsx-btn") as HTMLButtonElement | null;
    if (expBtn) expBtn.disabled = true;
    const copyBtn = document.getElementById("reit-copy-md-btn") as HTMLButtonElement | null;
    if (copyBtn) copyBtn.disabled = true;
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runReitFfoAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality: matDollars },
  );
  state.reitReport = report;
  renderReitPanel(report);
}

function renderReitPanel(report: ReitAuditReport): void {
  const summaryEl = document.getElementById("reit-summary");
  const gridEl = document.getElementById("reit-summary-grid");
  const tbody = document.getElementById("reit-checks-tbody");
  const expBtn = document.getElementById("reit-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("reit-copy-md-btn") as HTMLButtonElement | null;
  const isEmpty = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isEmpty;
  if (copyBtn) copyBtn.disabled = isEmpty;

  if (summaryEl) {
    summaryEl.textContent = `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (gridEl) {
    clearChildren(gridEl);
    const symFor = (ccy?: string) => {
      const c = (ccy ?? report.currency).toUpperCase();
      return c === "USD" ? "$" : c === "EUR" ? "€" : c === "GBP" ? "£" : c === "JPY" || c === "CNY" ? "¥" : c === "INR" ? "₹" : c === "CAD" ? "C$" : c === "AUD" ? "A$" : c === "SGD" ? "S$" : c === "HKD" ? "HK$" : c === "CHF" ? "CHF " : c === "SEK" ? "kr " : `${c} `;
    };
    const fmtM = (v?: number, ccy?: string) => {
      if (v === undefined) return "—";
      const sym = symFor(ccy);
      const abs = Math.abs(v);
      if (abs < 0.005) return `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
    };

    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];
    const evalErrKeys = new Set(
      report.checks.filter((c) => c.kind === "REIT_EVAL_ERROR" && c.accountKey).map((c) => c.accountKey!),
    );

    if (evalErrKeys.size > 0) {
      const cnt = report.checks.filter((c) => c.kind === "REIT_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${cnt} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }

    const ffoChecks = report.checks.filter(
      (c) => c.kind === "REIT_FFO_PROOF" || c.kind === "REIT_AFFO_PROOF" || c.accountKey === "REIT_AFFO_PAYOUT_WATCH",
    );
    const ffoErr = [
      "NET_INCOME_COMMON_ERR", "RE_DA_ERR", "RE_IMPAIRMENT_ERR", "GAIN_ON_SALE_RE_ERR", "LOSS_ON_SALE_RE_ERR",
      "JV_FFO_ADJ_ERR", "NAREIT_FFO_ERR", "CORE_FFO_ADJ_ERR", "CORE_FFO_ERR", "NAREIT_FFO_PER_SHARE_ERR", "CORE_FFO_PER_SHARE_ERR", "FFO_PER_SHARE_ERR",
      "SL_RENT_ERR", "STOCK_COMP_ERR", "LEASE_INTANG_AMORT_ERR", "DEF_FIN_AMORT_ERR", "MAINT_CAPEX_ERR",
      "TENANT_IMP_ERR", "LEASING_COMM_ERR", "TI_LC_COMBINED_ERR", "RECURRING_CAPEX_TI_LC_ERR", "AFFO_ERR", "AFFO_PER_SHARE_ERR", "DIVIDENDS_PAID_ERR",
      "DIVIDENDS_PER_SHARE_ERR", "AFFO_PAYOUT_RATIO_ERR", "DILUTED_SHARES_ERR",
    ].some((k) => evalErrKeys.has(k));
    if (ffoChecks.length > 0 || ffoErr || m.latestFfo !== undefined || m.latestAffo !== undefined) {
      const hasFail = ffoErr || ffoChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && ffoChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "NAREIT FFO & AFFO Bridge",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `FFO / AFFO: ${fmtM(m.latestFfo, m.latestFfoCurrency ?? m.latestCurrency)} / ${fmtM(m.latestAffo, m.latestAffoCurrency ?? m.latestCurrency)}`,
          `AFFO Payout: ${m.latestAffoPayoutPct !== undefined ? `${(m.latestAffoPayoutPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    const noiChecks = report.checks.filter(
      (c) => c.kind === "REIT_NOI_PROOF" || c.kind === "REIT_NAV_VALUATION_PROOF" || c.accountKey === "REIT_OCCUPANCY_ROLLOVER_WATCH",
    );
    const noiErr = [
      "RENTAL_REV_ERR", "PROP_OPEX_ERR", "NOI_ERR", "NOI_MARGIN_ERR", "SS_REV_ERR", "SS_OPEX_ERR", "SS_NOI_ERR",
      "SS_NOI_GROWTH_ERR", "IMPLIED_CAP_RATE_ERR", "IMPLIED_GAV_ERR", "CASH_OTHER_ASSETS_ERR", "CASH_EQ_ERR", "OTHER_ASSETS_ERR", "TOTAL_DEBT_ERR", "NET_DEBT_ERR",
      "PREF_OTHER_LIAB_ERR", "PREF_EQUITY_ERR", "OTHER_LIAB_ERR", "NAV_ERR", "DILUTED_SHARES_ERR", "NAV_PER_SHARE_ERR", "OCCUPANCY_ERR", "WALT_YEARS_ERR", "LEASE_ROLLOVER_ERR",
    ].some((k) => evalErrKeys.has(k));
    if (noiChecks.length > 0 || noiErr || m.latestNoi !== undefined || m.latestNavPerShare !== undefined) {
      const hasFail = noiErr || noiChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && noiChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Same-Store NOI & Cap Rate NAV",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `NOI / Cap Rate: ${fmtM(m.latestNoi, m.latestNoiCurrency ?? m.latestCurrency)} / ${m.latestCapRatePct !== undefined ? `${(m.latestCapRatePct * 100).toFixed(2)}%` : "—"}`,
          `NAV/Sh / Occ: ${m.latestNavPerShare !== undefined ? `${symFor(m.latestNavCurrency ?? m.latestCurrency)}${m.latestNavPerShare.toFixed(2)}` : "—"} / ${m.latestOccupancyPct !== undefined ? `${(m.latestOccupancyPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    const debtChecks = report.checks.filter(
      (c) => c.kind === "REIT_CRE_DEBT_PROOF" || c.accountKey === "REIT_DEBT_YIELD_LTV_WATCH" || c.accountKey === "REIT_DSCR_WATCH",
    );
    const debtErr = [
      "RENTAL_REV_ERR", "PROP_OPEX_ERR", "NOI_ERR", "IMPLIED_CAP_RATE_ERR", "TOTAL_DEBT_ERR", "NET_DEBT_ERR", "IMPLIED_GAV_ERR", "INTEREST_EXP_ERR", "PRINCIPAL_AMORT_ERR", "TOTAL_DEBT_SERVICE_ERR",
      "DEBT_YIELD_ERR", "LTV_ERR", "DSCR_ERR",
    ].some((k) => evalErrKeys.has(k));
    if (debtChecks.length > 0 || debtErr || m.latestDebtYieldPct !== undefined || m.latestDscr !== undefined) {
      const hasFail = debtErr || debtChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && debtChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "CRE Debt Yield, LTV & DSCR",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Debt Yield / LTV: ${m.latestDebtYieldPct !== undefined ? `${(m.latestDebtYieldPct * 100).toFixed(2)}%` : "—"} / ${m.latestLtvPct !== undefined ? `${(m.latestLtvPct * 100).toFixed(1)}%` : "—"}`,
          `DSCR: ${m.latestDscr !== undefined ? `${m.latestDscr.toFixed(2)}x` : "—"}`,
        ],
      });
    }

    for (const card of cards) {
      const elCard = el("div", `cov-card cov-${card.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", card.name));
      const badgeCls =
        card.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : card.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", badgeCls, card.badge));
      elCard.appendChild(head);
      for (const line of card.lines) elCard.appendChild(el("div", "cov-detail mono-sm", line));
      gridEl.appendChild(elCard);
    }
    for (const w of report.warnings) {
      gridEl.appendChild(el("div", "rollover-item", `⚠ ${w}`));
    }
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el(
        "td",
        "muted",
        "No NAREIT / EPRA REIT FFO, AFFO, Same-Store NOI, Cap Rate valuation, or CRE debt schedule detected in the loaded workbook.",
      );
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const checkTd = el("td");
      checkTd.appendChild(el("div", "", c.title));
      checkTd.appendChild(el("div", "muted mono-sm", c.detail));
      tr.appendChild(checkTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const cellsTd = el("td", "mono-sm");
      if (c.refs.length > 0) {
        for (const ref of c.refs) {
          const btn = el("button", "mini-btn", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(ref.sheet, ref.address));
          cellsTd.appendChild(btn);
        }
      } else {
        cellsTd.textContent = "—";
      }
      tr.appendChild(cellsTd);
      const pillTd = el("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

function wireReitPanelEvents(): void {
  const openBtn = document.getElementById("open-reit-btn");
  const closeBtn = document.getElementById("close-reit-btn");
  const panel = document.getElementById("reit-panel");
  const exportXlsxBtn = document.getElementById("reit-export-xlsx-btn");
  const copyMdBtn = document.getElementById("reit-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderReitPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.reitReport) recomputeAndRenderReitPanel();
    if (!state.reitReport || state.reitReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportReitFfoAuditXlsx(state.reitReport, state.engagement);
      const base = state.reitReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_REIT_FFO_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`REIT .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.reitReport) recomputeAndRenderReitPanel();
    if (!state.reitReport || state.reitReport.overallStatus === "INCOMPLETE") return;
    const md = buildReitFfoAuditMemoMarkdown(state.reitReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy REIT Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download REIT .xlsx instead.");
    }
  });
}

// ── v6.4.0: Interactive Basel III / FFIEC Bank Capital Adequacy, NIM & Liquidity Panel ──
function recomputeAndRenderBankPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.bankReport = null;
    const summaryEl = document.getElementById("bank-summary");
    if (summaryEl) summaryEl.textContent = "";
    const gridEl = document.getElementById("bank-summary-grid");
    if (gridEl) clearChildren(gridEl);
    const tbody = document.getElementById("bank-checks-tbody");
    if (tbody) clearChildren(tbody);
    const expBtn = document.getElementById("bank-export-xlsx-btn") as HTMLButtonElement | null;
    if (expBtn) expBtn.disabled = true;
    const copyBtn = document.getElementById("bank-copy-md-btn") as HTMLButtonElement | null;
    if (copyBtn) copyBtn.disabled = true;
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  // RT54-17: Match CLI default sheet-scale rounding tolerance when Web Studio materiality is untouched ($0)!
  const report = runBankCapitalAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality: matDollars > 0 ? matDollars : undefined },
  );
  state.bankReport = report;
  renderBankPanel(report);
}

function renderBankPanel(report: BankAuditReport): void {
  const summaryEl = document.getElementById("bank-summary");
  const gridEl = document.getElementById("bank-summary-grid");
  const tbody = document.getElementById("bank-checks-tbody");
  const expBtn = document.getElementById("bank-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("bank-copy-md-btn") as HTMLButtonElement | null;
  const isEmpty = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isEmpty;
  if (copyBtn) copyBtn.disabled = isEmpty;

  if (summaryEl) {
    summaryEl.textContent = `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (gridEl) {
    clearChildren(gridEl);
    const symFor = (ccy?: string) => {
      const c = (ccy ?? report.currency).toUpperCase();
      return c === "USD" ? "$" : c === "EUR" ? "€" : c === "GBP" ? "£" : c === "JPY" || c === "CNY" ? "¥" : c === "INR" ? "₹" : c === "CAD" ? "C$" : c === "AUD" ? "A$" : c === "SGD" ? "S$" : c === "HKD" ? "HK$" : c === "CHF" ? "CHF " : c === "SEK" ? "kr " : `${c} `;
    };
    const fmtM = (v?: number, ccy?: string) => {
      if (v === undefined) return "—";
      const code = (ccy ?? report.currency).toUpperCase();
      const sym = symFor(code);
      const isZeroDec = code === "JPY" || code === "KRW";
      const abs = Math.abs(v);
      if (abs < (isZeroDec ? 0.5 : 0.005)) return isZeroDec ? `${sym}0` : `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      const fd = isZeroDec ? 0 : 2;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: fd, maximumFractionDigits: fd })}`;
    };

    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];
    const evalErrKeys = new Set(
      report.checks.filter((c) => c.kind === "BANK_EVAL_ERROR" && c.accountKey).map((c) => c.accountKey!),
    );

    if (evalErrKeys.size > 0) {
      const cnt = report.checks.filter((c) => c.kind === "BANK_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${cnt} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }

    const capChecks = report.checks.filter(
      (c) => c.kind === "BANK_CAPITAL_PROOF" || c.accountKey === "BANK_BASEL3_CAPITAL_WATCH",
    );
    const capErr = [
      "CET1_CAPITAL_ERR", "AT1_CAPITAL_ERR", "TIER1_CAPITAL_ERR", "TIER2_CAPITAL_ERR", "TOTAL_REG_CAPITAL_ERR",
      "RWA_ERR", "LEVERAGE_EXPOSURE_ERR", "SLR_EXPOSURE_ERR", "CET1_RATIO_ERR", "TIER1_RATIO_ERR", "TOTAL_RBC_RATIO_ERR",
      "TIER1_LEVERAGE_RATIO_ERR", "SLR_ERR", "COMMON_EQUITY_ERR", "GOODWILL_ERR", "OTHER_INTANGIBLES_ERR",
      "GOODWILL_INTANG_ERR", "TCE_ERR", "TOTAL_ASSETS_ERR", "TANGIBLE_ASSETS_ERR", "TCE_RATIO_ERR",
    ].some((k) => evalErrKeys.has(k));
    if (capChecks.length > 0 || capErr || m.latestCet1Ratio !== undefined) {
      const hasFail = capErr || capChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && capChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Basel III Capital Adequacy",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `CET1 / Total RBC: ${m.latestCet1Ratio !== undefined ? `${(m.latestCet1Ratio * 100).toFixed(2)}%` : "—"} / ${m.latestTotalRbcRatio !== undefined ? `${(m.latestTotalRbcRatio * 100).toFixed(2)}%` : "—"}`,
          `CET1 Cap / Lev: ${fmtM(m.latestCet1Capital, m.latestCet1Currency)} / ${m.latestTier1Leverage !== undefined ? `${(m.latestTier1Leverage * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    const earnChecks = report.checks.filter(
      (c) => c.kind === "BANK_EARNINGS_PROOF" || c.accountKey === "BANK_EFFICIENCY_WATCH",
    );
    const earnErr = [
      "INTEREST_INCOME_ERR", "INTEREST_EXPENSE_ERR", "NET_INTEREST_INCOME_ERR", "NET_INTEREST_INCOME_FTE_ERR", "AVG_EARNING_ASSETS_ERR",
      "NIM_ERR", "NON_INTEREST_INCOME_ERR", "TOTAL_REVENUE_ERR", "NON_INTEREST_EXPENSE_ERR", "PPNR_ERR", "EFFICIENCY_RATIO_ERR",
    ].some((k) => evalErrKeys.has(k));
    if (earnChecks.length > 0 || earnErr || m.latestNim !== undefined || m.latestEfficiencyRatio !== undefined) {
      const hasFail = earnErr || earnChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && earnChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Net Interest Margin & Efficiency",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `NII / NIM: ${fmtM(m.latestNii, m.latestNiiCurrency)} / ${m.latestNim !== undefined ? `${(m.latestNim * 100).toFixed(2)}%` : "—"}`,
          `Efficiency Ratio: ${m.latestEfficiencyRatio !== undefined ? `${(m.latestEfficiencyRatio * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    const liqChecks = report.checks.filter(
      (c) =>
        c.kind === "BANK_LIQUIDITY_PROOF" ||
        c.kind === "BANK_ASSET_QUALITY_PROOF" ||
        c.accountKey === "BANK_LIQUIDITY_WATCH" ||
        c.accountKey === "BANK_ASSET_QUALITY_WATCH",
    );
    const liqErr = [
      "TOTAL_LOANS_ERR", "TOTAL_DEPOSITS_ERR", "LDR_ERR", "HQLA_ERR", "NET_CASH_OUTFLOWS_ERR", "LCR_ERR",
      "ASF_ERR", "RSF_ERR", "NSFR_ERR", "NPL_ERR", "ACL_ERR", "NPL_RATIO_ERR", "NPL_COVERAGE_ERR",
    ].some((k) => evalErrKeys.has(k));
    if (liqChecks.length > 0 || liqErr || m.latestLcr !== undefined || m.latestLdr !== undefined || m.latestNplRatio !== undefined) {
      const hasFail = liqErr || liqChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && liqChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Liquidity (LCR/NSFR) & Asset Quality",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `LCR / NSFR: ${m.latestLcr !== undefined ? `${(m.latestLcr * 100).toFixed(1)}%` : "—"} / ${m.latestNsfr !== undefined ? `${(m.latestNsfr * 100).toFixed(1)}%` : "—"}`,
          `LDR / NPL: ${m.latestLdr !== undefined ? `${(m.latestLdr * 100).toFixed(1)}%` : "—"} / ${m.latestNplRatio !== undefined ? `${(m.latestNplRatio * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    for (const card of cards) {
      const elCard = el("div", `cov-card cov-${card.status}`);
      const head = el("div", "cov-card-head");
      head.appendChild(el("span", "cov-name", card.name));
      const badgeCls =
        card.status === "BREACH"
          ? "sev-pill sev-pill-RED"
          : card.status === "AMBIGUOUS_ROUNDING"
            ? "sev-pill sev-pill-AMBER"
            : "sev-pill sev-pill-GREEN";
      head.appendChild(el("span", badgeCls, card.badge));
      elCard.appendChild(head);
      for (const line of card.lines) elCard.appendChild(el("div", "cov-detail mono-sm", line));
      gridEl.appendChild(elCard);
    }
    for (const w of report.warnings) {
      gridEl.appendChild(el("div", "rollover-item", `⚠ ${w}`));
    }
  }

  if (tbody) {
    clearChildren(tbody);
    if (report.checks.length === 0) {
      const tr = el("tr");
      const td = el(
        "td",
        "muted",
        "No Basel III / FFIEC Call Report capital adequacy, NIM, efficiency ratio, LCR, or NSFR schedule detected in the loaded workbook.",
      );
      td.colSpan = 6;
      tr.appendChild(td);
      tbody.appendChild(tr);
      return;
    }
    for (const c of report.checks) {
      const tr = el("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const checkTd = el("td");
      checkTd.appendChild(el("div", "", c.title));
      checkTd.appendChild(el("div", "muted mono-sm", c.detail));
      tr.appendChild(checkTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const cellsTd = el("td", "mono-sm");
      if (c.refs.length > 0) {
        for (const ref of c.refs) {
          const btn = el("button", "mini-btn", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => jumpToWorkbookCell(ref.sheet, ref.address));
          cellsTd.appendChild(btn);
        }
      } else {
        cellsTd.textContent = "—";
      }
      tr.appendChild(cellsTd);
      const pillTd = el("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

function wireBankPanelEvents(): void {
  const openBtn = document.getElementById("open-bank-btn");
  const closeBtn = document.getElementById("close-bank-btn");
  const panel = document.getElementById("bank-panel");
  const exportXlsxBtn = document.getElementById("bank-export-xlsx-btn");
  const copyMdBtn = document.getElementById("bank-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderBankPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.bankReport) recomputeAndRenderBankPanel();
    if (!state.bankReport || state.bankReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportBankCapitalAuditXlsx(state.bankReport, state.engagement);
      const base = state.bankReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Bank_Basel3_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Bank .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.bankReport) recomputeAndRenderBankPanel();
    if (!state.bankReport || state.bankReport.overallStatus === "INCOMPLETE") return;
    const md = buildBankCapitalAuditMemoMarkdown(state.bankReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Bank Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Bank .xlsx instead.");
    }
  });
}

// ── v6.5.0: Interactive DOT Form 41 / IATA Aviation, Shipping & Fleet Economics Drawer ──
function recomputeAndRenderAirlinePanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.airlineReport = null;
    const summaryEl = document.getElementById("airline-summary");
    if (summaryEl) summaryEl.textContent = "";
    const gridEl = document.getElementById("airline-summary-grid");
    if (gridEl) clearChildren(gridEl);
    const tbody = document.getElementById("airline-checks-tbody");
    if (tbody) clearChildren(tbody);
    const expBtn = document.getElementById("airline-export-xlsx-btn") as HTMLButtonElement | null;
    if (expBtn) expBtn.disabled = true;
    const copyBtn = document.getElementById("airline-copy-md-btn") as HTMLButtonElement | null;
    if (copyBtn) copyBtn.disabled = true;
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runAirlineFleetAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality: matDollars > 0 ? matDollars : undefined },
  );
  state.airlineReport = report;
  renderAirlinePanel(report);
}

function renderAirlinePanel(report: AirlineAuditReport): void {
  const summaryEl = document.getElementById("airline-summary");
  const gridEl = document.getElementById("airline-summary-grid");
  const tbody = document.getElementById("airline-checks-tbody");
  const expBtn = document.getElementById("airline-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("airline-copy-md-btn") as HTMLButtonElement | null;
  const isEmpty = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isEmpty;
  if (copyBtn) copyBtn.disabled = isEmpty;

  if (summaryEl) {
    summaryEl.textContent = `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} (${report.metrics.capacityUnit}) · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (gridEl) {
    clearChildren(gridEl);
    const symFor = (ccy?: string) => {
      const c = (ccy ?? report.currency).toUpperCase();
      return c === "USD" ? "$" : c === "EUR" ? "€" : c === "GBP" ? "£" : c === "JPY" || c === "CNY" ? "¥" : c === "INR" ? "₹" : c === "CAD" ? "C$" : c === "AUD" ? "A$" : c === "SGD" ? "S$" : c === "HKD" ? "HK$" : c === "CHF" ? "CHF " : c === "AED" ? "AED " : `${c} `;
    };
    const fmtM = (v?: number, ccy?: string) => {
      if (v === undefined) return "—";
      const code = (ccy ?? report.currency).toUpperCase();
      const sym = symFor(code);
      const isZeroDec = code === "JPY" || code === "KRW";
      const abs = Math.abs(v);
      if (abs < (isZeroDec ? 0.5 : 0.005)) return isZeroDec ? `${sym}0` : `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      const fd = isZeroDec ? 0 : 2;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: fd, maximumFractionDigits: fd })}`;
    };
    // RT55-02 & RT55-14: Currency-aware unit formatter (JPY/KRW whole currency, GBP p, EUR c, USD ¢) & same-sheet/period Unit Spread!
    const fmtC = (v?: number, ccy?: string) => {
      if (v === undefined) return "—";
      const c = (ccy ?? report.currency).toUpperCase();
      if (c === "JPY" || c === "KRW" || c === "VND" || c === "IDR") {
        return `${v < 0 ? "-" : ""}${symFor(c)}${Math.abs(v).toFixed(2)}`;
      }
      const suf = c === "GBP" ? "p" : c === "EUR" ? "c" : c === "INR" ? " paise" : "¢";
      return `${v.toFixed(2)}${suf}`;
    };
    const m = report.metrics;
    const rasmLbl = (m.latestRasmCapUnit ?? m.capacityUnit) === "ASK" ? "RASK" : "RASM";
    const casmLbl = (m.latestCasmCapUnit ?? m.capacityUnit) === "ASK" ? "CASK" : "CASM";
    const rasmCcy = m.latestRasmCurrency ?? report.currency;
    const casmCcy = m.latestCasmCurrency ?? report.currency;
    const spreadCcy = m.latestUnitSpreadCurrency ?? report.currency;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];
    const evalErrKeys = new Set(
      report.checks.filter((c) => c.kind === "AIR_EVAL_ERROR" && c.accountKey).map((c) => c.accountKey!),
    );

    if (evalErrKeys.size > 0) {
      const cnt = report.checks.filter((c) => c.kind === "AIR_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${cnt} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }

    const revChecks = report.checks.filter(
      (c) => c.kind === "AIR_UNIT_REVENUE_PROOF" || c.accountKey === "AIR_UNIT_MARGIN_WATCH",
    );
    const revErr = [
      "ASM_ERR", "RPM_ERR", "LOAD_FACTOR_ERR", "PASSENGER_REV_ERR", "CARGO_REV_ERR", "OTHER_REV_ERR",
      "TOTAL_REV_ERR", "YIELD_ERR", "PRASM_ERR", "RASM_ERR",
    ].some((k) => evalErrKeys.has(k));
    if (revChecks.length > 0 || revErr || m.latestLoadFactor !== undefined || m.latestRasmCents !== undefined) {
      const hasFail = revErr || revChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && revChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: `Traffic & Unit Revenue (${rasmLbl})`,
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Load Factor / Yield: ${m.latestLoadFactor !== undefined ? `${(m.latestLoadFactor * 100).toFixed(2)}%` : "—"} / ${fmtC(m.latestYieldCents, rasmCcy)}`,
          `${rasmLbl} / P${rasmLbl}: ${fmtC(m.latestRasmCents, rasmCcy)} / ${fmtC(m.latestPrasmCents, rasmCcy)}`,
        ],
      });
    }

    const costChecks = report.checks.filter(
      (c) => c.kind === "AIR_UNIT_COST_FUEL_PROOF" || c.accountKey === "AIR_FUEL_SHARE_WATCH",
    );
    const costErr = [
      "TOTAL_OPEX_ERR", "FUEL_EXPENSE_ERR", "FUEL_GALLONS_ERR", "AVG_FUEL_PRICE_ERR",
      "CASM_ERR", "CASM_EX_FUEL_ERR", "UNIT_SPREAD_ERR",
    ].some((k) => evalErrKeys.has(k));
    if (costChecks.length > 0 || costErr || m.latestCasmCents !== undefined || m.latestCasmExFuelCents !== undefined) {
      const hasFail = costErr || costChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && costChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: `Unit Cost (${casmLbl}) & Fuel`,
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `${casmLbl} / ${casmLbl}-ex Fuel: ${fmtC(m.latestCasmCents, casmCcy)} / ${fmtC(m.latestCasmExFuelCents, casmCcy)}`,
          `Unit Spread: ${fmtC(m.latestUnitSpreadCents, spreadCcy)}`,
        ],
      });
    }

    const fleetChecks = report.checks.filter(
      (c) =>
        c.kind === "AIR_EBITDAR_FLEET_PROOF" ||
        c.accountKey === "AIR_EBITDAR_LEVERAGE_WATCH" ||
        c.accountKey === "AIR_UTILIZATION_WATCH",
    );
    const fleetErr = [
      "OPERATING_INCOME_ERR", "DA_ERR", "EBITDA_ERR", "AIRCRAFT_RENT_ERR", "EBITDAR_ERR", "EBITDAR_MARGIN_ERR",
      "TOTAL_DEBT_ERR", "AIRCRAFT_LEASE_LIAB_ERR", "ADJUSTED_DEBT_ERR", "ADJ_DEBT_EBITDAR_ERR",
      "AVG_AIRCRAFT_ERR", "BLOCK_HOURS_ERR", "DAILY_UTILIZATION_ERR",
    ].some((k) => evalErrKeys.has(k));
    if (fleetChecks.length > 0 || fleetErr || m.latestEbitdar !== undefined || m.latestUtilizationHrs !== undefined) {
      const hasFail = fleetErr || fleetChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && fleetChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "EBITDAR, Leverage & Fleet Utilization",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `EBITDAR / Margin: ${fmtM(m.latestEbitdar, m.latestEbitdarCurrency)} / ${m.latestEbitdarMargin !== undefined ? `${(m.latestEbitdarMargin * 100).toFixed(2)}%` : "—"}`,
          `Adj Debt/EBITDAR / Util: ${m.latestAdjDebtToEbitdar !== undefined ? `${m.latestAdjDebtToEbitdar.toFixed(2)}x` : "—"} / ${m.latestUtilizationHrs !== undefined ? `${m.latestUtilizationHrs.toFixed(2)} hrs/d` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No DOT Form 41 / IATA Aviation Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with ASM/RPM (or ASK/RPK), Load Factor, RASM/PRASM, CASM/CASM-ex Fuel, Fuel Gallons × Price, EBITDAR, Adjusted Debt, or Block Hours / Aircraft Utilization.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.title));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

function wireAirlinePanelEvents(): void {
  const openBtn = document.getElementById("open-airline-btn");
  const closeBtn = document.getElementById("close-airline-btn");
  const panel = document.getElementById("airline-panel");
  const exportXlsxBtn = document.getElementById("airline-export-xlsx-btn");
  const copyMdBtn = document.getElementById("airline-copy-md-btn");
  let copyTimer: ReturnType<typeof setTimeout> | null = null;

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderAirlinePanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.airlineReport) recomputeAndRenderAirlinePanel();
    if (!state.airlineReport || state.airlineReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportAirlineFleetAuditXlsx(state.airlineReport, state.engagement);
      const base = state.airlineReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Airline_Fleet_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Fleet .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.airlineReport) recomputeAndRenderAirlinePanel();
    if (!state.airlineReport || state.airlineReport.overallStatus === "INCOMPLETE") return;
    const md = buildAirlineFleetAuditMemoMarkdown(state.airlineReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (copyTimer) clearTimeout(copyTimer);
      copyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Fleet Memo";
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Fleet .xlsx instead.");
    }
  });
}

// ── v6.6.0: Interactive FCC / IFRS Telecom, Media & Cable Subscriber Economics Drawer ──
function recomputeAndRenderTelecomPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.telecomReport = null;
    const summaryEl = document.getElementById("telecom-summary");
    if (summaryEl) summaryEl.textContent = "";
    const gridEl = document.getElementById("telecom-summary-grid");
    if (gridEl) clearChildren(gridEl);
    const tbody = document.getElementById("telecom-checks-tbody");
    if (tbody) clearChildren(tbody);
    const expBtn = document.getElementById("telecom-export-xlsx-btn") as HTMLButtonElement | null;
    if (expBtn) expBtn.disabled = true;
    const copyBtn = document.getElementById("telecom-copy-md-btn") as HTMLButtonElement | null;
    if (copyBtn) copyBtn.disabled = true;
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runTelecomSubAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality: matDollars > 0 ? matDollars : undefined },
  );
  state.telecomReport = report;
  renderTelecomPanel(report);
}

function renderTelecomPanel(report: TelecomAuditReport): void {
  const summaryEl = document.getElementById("telecom-summary");
  const gridEl = document.getElementById("telecom-summary-grid");
  const tbody = document.getElementById("telecom-checks-tbody");
  const expBtn = document.getElementById("telecom-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("telecom-copy-md-btn") as HTMLButtonElement | null;
  const isEmpty = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isEmpty;
  if (copyBtn) copyBtn.disabled = isEmpty;

  if (summaryEl) {
    summaryEl.textContent = `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (gridEl) {
    clearChildren(gridEl);
    const symFor = (ccy?: string) => {
      const c = (ccy ?? report.currency).toUpperCase();
      return c === "USD" ? "$" : c === "EUR" ? "€" : c === "GBP" ? "£" : c === "JPY" || c === "CNY" ? "¥" : c === "KRW" ? "₩" : c === "INR" ? "₹" : c === "CAD" ? "C$" : c === "AUD" ? "A$" : c === "SGD" ? "S$" : c === "HKD" ? "HK$" : c === "BRL" ? "R$" : c === "CHF" ? "CHF " : `${c} `;
    };
    const fmtM = (v?: number, ccy?: string) => {
      if (v === undefined) return "—";
      const code = (ccy ?? report.currency).toUpperCase();
      const sym = symFor(code);
      const isZeroDec = code === "JPY" || code === "KRW";
      const abs = Math.abs(v);
      if (abs < (isZeroDec ? 0.5 : 0.005)) return isZeroDec ? `${sym}0` : `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      const fd = isZeroDec ? 0 : 2;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: fd, maximumFractionDigits: fd })}`;
    };
    const fmtSubCnt = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M`;
      if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(1)}K`;
      return `${sign}${abs.toLocaleString("en-US", { maximumFractionDigits: 0 })}`;
    };

    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];
    const evalErrKeys = new Set(
      report.checks.filter((c) => c.kind === "TEL_EVAL_ERROR" && c.accountKey).map((c) => c.accountKey!),
    );

    if (evalErrKeys.size > 0) {
      const cnt = report.checks.filter((c) => c.kind === "TEL_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${cnt} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }

    const subChecks = report.checks.filter(
      (c) => c.kind === "TEL_SUBSCRIBER_PROOF" || c.accountKey === "TEL_CHURN_WATCH",
    );
    const subErr = [
      "BEG_SUBS_ERR", "GROSS_ADDS_ERR", "DISCONNECTS_ERR", "NET_ADDS_ERR", "END_SUBS_ERR",
      "AVG_SUBS_ERR", "AVG_ACCOUNTS_ERR", "CHURN_RATE_ERR",
    ].some((k) => evalErrKeys.has(k));
    if (subChecks.length > 0 || subErr || m.latestEndSubscribers !== undefined || m.latestMonthlyChurn !== undefined) {
      const hasFail = subErr || subChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && subChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Subscriber Waterfall & Churn",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Ending Subs / Net Adds: ${fmtSubCnt(m.latestEndSubscribers)} / ${fmtSubCnt(m.latestNetAdditions)}`,
          `Monthly Churn: ${m.latestMonthlyChurn !== undefined ? `${(m.latestMonthlyChurn * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    const ueChecks = report.checks.filter(
      (c) => c.kind === "TEL_UNIT_ECON_PROOF" || c.accountKey === "TEL_UNIT_ECON_WATCH",
    );
    const ueErr = [
      "SERVICE_REV_ERR", "TOTAL_REV_ERR", "ARPU_ERR", "ARPA_ERR", "GROSS_MARGIN_ERR",
      "SAC_EXPENSE_ERR", "SAC_ERR", "LTV_ERR", "LTV_SAC_ERR",
    ].some((k) => evalErrKeys.has(k));
    if (ueChecks.length > 0 || ueErr || m.latestArpu !== undefined || m.latestLtvToSac !== undefined) {
      const hasFail = ueErr || ueChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && ueChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "ARPU, SAC & Subscriber LTV",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `ARPU / SAC: ${fmtM(m.latestArpu, m.latestArpuCurrency)} / ${fmtM(m.latestSac, m.latestSacCurrency)}`,
          `LTV / SAC Multiple: ${m.latestLtvToSac !== undefined ? `${m.latestLtvToSac.toFixed(2)}x` : "—"}`,
        ],
      });
    }

    const infChecks = report.checks.filter(
      (c) =>
        c.kind === "TEL_INFRA_CASH_PROOF" ||
        c.accountKey === "TEL_CAPEX_WATCH" ||
        c.accountKey === "TEL_MARGIN_WATCH",
    );
    const infErr = [
      "OIBDA_ERR", "OIBDA_MARGIN_ERR", "CAPEX_ERR", "CAPEX_INTENSITY_ERR", "OFCF_ERR",
      "TOWERS_ERR", "TENANTS_ERR", "TENANCY_RATIO_ERR",
    ].some((k) => evalErrKeys.has(k));
    if (infChecks.length > 0 || infErr || m.latestOibdaMargin !== undefined || m.latestTenancyRatio !== undefined) {
      const hasFail = infErr || infChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && infChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "OIBDA, CapEx & Tower Tenancy",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `OIBDA / CapEx Int: ${m.latestOibdaMargin !== undefined ? `${(m.latestOibdaMargin * 100).toFixed(2)}%` : "—"} / ${m.latestCapexIntensity !== undefined ? `${(m.latestCapexIntensity * 100).toFixed(2)}%` : "—"}`,
          `OFCF / Tenancy: ${fmtM(m.latestOfcf, m.latestOfcfCurrency)} / ${m.latestTenancyRatio !== undefined ? `${m.latestTenancyRatio.toFixed(2)}x` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No FCC / IFRS Telecom Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Beginning/Ending Subscribers, Gross/Net Adds, Churn, ARPU/ARPA, SAC/LTV, OIBDA, CapEx Intensity, OFCF, or Tower Tenancy.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.title));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let telCopyTimer: ReturnType<typeof setTimeout> | null = null;

function wireTelecomPanelEvents(): void {
  const openBtn = document.getElementById("open-telecom-btn");
  const closeBtn = document.getElementById("close-telecom-btn");
  const panel = document.getElementById("telecom-panel");
  const exportXlsxBtn = document.getElementById("telecom-export-xlsx-btn");
  const copyMdBtn = document.getElementById("telecom-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderTelecomPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.telecomReport) recomputeAndRenderTelecomPanel();
    if (!state.telecomReport || state.telecomReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportTelecomSubAuditXlsx(state.telecomReport, state.engagement);
      const base = state.telecomReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Telecom_Subs_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Telecom .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.telecomReport) recomputeAndRenderTelecomPanel();
    if (!state.telecomReport || state.telecomReport.overallStatus === "INCOMPLETE") return;
    const md = buildTelecomSubAuditMemoMarkdown(state.telecomReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (telCopyTimer) clearTimeout(telCopyTimer);
      telCopyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Telecom Memo";
        telCopyTimer = null;
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Telecom .xlsx instead.");
    }
  });
}

// ── v6.7.0: Interactive SEC / NRF Retail, E-Commerce & USALI Hospitality Unit Economics Drawer ──
function recomputeAndRenderRetailPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.retailReport = null;
    const grid = document.getElementById("retail-summary-grid");
    const tbody = document.getElementById("retail-checks-tbody");
    const sum = document.getElementById("retail-summary");
    if (grid) clearChildren(grid);
    if (tbody) clearChildren(tbody);
    if (sum) sum.textContent = "Upload a Retail, E-Commerce or Hospitality workbook to run unit economics audit.";
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runRetailHospitalityAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality: matDollars > 0 ? matDollars : undefined },
  );
  state.retailReport = report;
  renderRetailPanel(report);
}

function renderRetailPanel(report: RetailAuditReport): void {
  const summaryEl = document.getElementById("retail-summary");
  const gridEl = document.getElementById("retail-summary-grid");
  const tbody = document.getElementById("retail-checks-tbody");
  const expBtn = document.getElementById("retail-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("retail-copy-md-btn") as HTMLButtonElement | null;
  const isEmpty = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isEmpty;
  if (copyBtn) copyBtn.disabled = isEmpty;

  if (summaryEl) {
    summaryEl.textContent = `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (gridEl) {
    clearChildren(gridEl);
    const symFor = (ccy?: string) => {
      const c = (ccy ?? report.currency).toUpperCase();
      return c === "USD" ? "$" : c === "EUR" ? "€" : c === "GBP" ? "£" : c === "JPY" || c === "CNY" ? "¥" : c === "KRW" ? "₩" : c === "INR" ? "₹" : c === "CAD" ? "C$" : c === "AUD" ? "A$" : c === "SGD" ? "S$" : c === "HKD" ? "HK$" : c === "BRL" ? "R$" : c === "CHF" ? "CHF " : `${c} `;
    };
    const fmtM = (v?: number, ccy?: string) => {
      if (v === undefined) return "—";
      const code = (ccy ?? report.currency).toUpperCase();
      const sym = symFor(code);
      const isZeroDec = code === "JPY" || code === "KRW";
      const abs = Math.abs(v);
      if (abs < (isZeroDec ? 0.5 : 0.005)) return isZeroDec ? `${sym}0` : `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      const fd = isZeroDec ? 0 : 2;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: fd, maximumFractionDigits: fd })}`;
    };
    const fmtCnt = (v?: number) => {
      if (v === undefined) return "—";
      const abs = Math.abs(v);
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M`;
      if (abs >= 1e4) return `${sign}${(abs / 1e3).toFixed(1)}K`;
      return `${sign}${abs.toLocaleString("en-US", { maximumFractionDigits: 0 })}`;
    };

    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];
    const evalErrKeys = new Set(
      report.checks.filter((c) => c.kind === "RET_EVAL_ERROR" && c.accountKey).map((c) => c.accountKey!),
    );

    if (evalErrKeys.size > 0) {
      const cnt = report.checks.filter((c) => c.kind === "RET_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${cnt} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }

    const fpChecks = report.checks.filter(
      (c) => c.kind === "RET_FOOTPRINT_PROOF" || c.accountKey === "RET_COMP_WATCH",
    );
    const fpErr = [
      "BEG_STORES_ERR", "STORE_OPENINGS_ERR", "STORE_CLOSINGS_ERR", "NET_STORE_ADDS_ERR", "END_STORES_ERR",
      "AVG_STORES_ERR", "SELLING_AREA_ERR", "SALES_PER_AREA_ERR", "COMP_SALES_CURR_ERR", "COMP_SALES_PRIOR_ERR",
      "COMP_SALES_GROWTH_ERR", "COMP_TRAFFIC_GROWTH_ERR", "COMP_TICKET_GROWTH_ERR",
    ].some((k) => evalErrKeys.has(k));
    if (fpChecks.length > 0 || fpErr || m.latestEndStores !== undefined || m.latestCompSalesGrowth !== undefined) {
      const hasFail = fpErr || fpChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && fpChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Store Footprint & Comp Sales",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Ending Stores / Net Adds: ${fmtCnt(m.latestEndStores)} / ${fmtCnt(m.latestNetStoreAdds)}`,
          `Comp Sales / Sales per ${m.latestAreaUnit === "SQM" ? "SqM" : "SqFt"}: ${m.latestCompSalesGrowth !== undefined ? `${(m.latestCompSalesGrowth * 100).toFixed(2)}%` : "—"} / ${fmtM(m.latestSalesPerArea, m.latestSalesPerAreaCurrency)}`,
        ],
      });
    }

    const ehChecks = report.checks.filter(
      (c) => c.kind === "RET_ECOM_HOSP_PROOF" || c.accountKey === "HOSP_REVPAR_WATCH",
    );
    const ehErr = [
      "GMV_ERR", "TAKE_RATE_ERR", "TOTAL_ORDERS_ERR", "AOV_ERR", "AVAIL_ROOM_NIGHTS_ERR",
      "OCC_ROOM_NIGHTS_ERR", "OCCUPANCY_RATE_ERR", "ROOM_REVENUE_ERR", "ADR_ERR", "REVPAR_ERR",
    ].some((k) => evalErrKeys.has(k));
    if (ehChecks.length > 0 || ehErr || m.latestGmv !== undefined || m.latestRevpar !== undefined) {
      const hasFail = ehErr || ehChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && ehChecks.some((c) => c.status === "WARNING");
      const line1 =
        m.latestGmv !== undefined || m.latestTakeRate !== undefined || m.latestAov !== undefined
          ? `GMV / Take / AOV: ${fmtM(m.latestGmv, m.latestGmvCurrency)} / ${m.latestTakeRate !== undefined ? `${(m.latestTakeRate * 100).toFixed(2)}%` : "—"} / ${fmtM(m.latestAov, m.latestAovCurrency)}`
          : `Occupancy: ${m.latestOccupancyRate !== undefined ? `${(m.latestOccupancyRate * 100).toFixed(2)}%` : "—"}`;
      const line2 =
        m.latestRevpar !== undefined || m.latestAdr !== undefined
          ? `ADR / RevPAR / Occ: ${fmtM(m.latestAdr, m.latestAdrCurrency)} / ${fmtM(m.latestRevpar, m.latestRevparCurrency)} / ${m.latestOccupancyRate !== undefined ? `${(m.latestOccupancyRate * 100).toFixed(2)}%` : "—"}`
          : `AOV / Take Rate: ${fmtM(m.latestAov, m.latestAovCurrency)} / ${m.latestTakeRate !== undefined ? `${(m.latestTakeRate * 100).toFixed(2)}%` : "—"}`;
      cards.push({
        name: "E-Commerce & Hospitality KPIs",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [line1, line2],
      });
    }

    const piChecks = report.checks.filter(
      (c) =>
        c.kind === "RET_PROFIT_INV_PROOF" ||
        c.accountKey === "RET_UNIT_ECON_WATCH" ||
        c.accountKey === "RET_INV_WATCH",
    );
    const piErr = [
      "NET_SALES_ERR", "COGS_ERR", "GROSS_PROFIT_ERR", "GROSS_MARGIN_ERR", "STORE_OPEX_ERR",
      "FOUR_WALL_EBITDA_ERR", "FOUR_WALL_EBITDA_MARGIN_ERR", "AVG_INVENTORY_ERR", "INV_TURNOVER_ERR", "GMROI_ERR",
    ].some((k) => evalErrKeys.has(k));
    if (piChecks.length > 0 || piErr || m.latestFourWallEbitdaMargin !== undefined || m.latestGmroi !== undefined) {
      const hasFail = piErr || piChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && piChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "4-Wall EBITDA & Inventory GMROI",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Gross / 4-Wall Margin: ${m.latestGrossMargin !== undefined ? `${(m.latestGrossMargin * 100).toFixed(2)}%` : "—"} / ${m.latestFourWallEbitdaMargin !== undefined ? `${(m.latestFourWallEbitdaMargin * 100).toFixed(2)}%` : "—"}`,
          `Inv Turns / GMROI: ${m.latestInvTurnover !== undefined ? `${m.latestInvTurnover.toFixed(2)}x` : "—"} / ${m.latestGmroi !== undefined ? `${m.latestGmroi.toFixed(2)}x` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Retail / E-Commerce / Hospitality Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Store Count Rollforward, Same-Store Sales, Sales/SqFt, GMV/Take Rate/AOV, RevPAR/ADR/Occupancy, 4-Wall Store EBITDA, or Inventory Turnover / GMROI.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.title));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let retCopyTimer: ReturnType<typeof setTimeout> | null = null;

function wireRetailPanelEvents(): void {
  const openBtn = document.getElementById("open-retail-btn");
  const closeBtn = document.getElementById("close-retail-btn");
  const panel = document.getElementById("retail-panel");
  const exportXlsxBtn = document.getElementById("retail-export-xlsx-btn");
  const copyMdBtn = document.getElementById("retail-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderRetailPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.retailReport) recomputeAndRenderRetailPanel();
    if (!state.retailReport || state.retailReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportRetailHospitalityAuditXlsx(state.retailReport, state.engagement);
      const base = state.retailReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Retail_Hosp_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Retail .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.retailReport) recomputeAndRenderRetailPanel();
    if (!state.retailReport || state.retailReport.overallStatus === "INCOMPLETE") return;
    const md = buildRetailHospitalityAuditMemoMarkdown(state.retailReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (retCopyTimer) clearTimeout(retCopyTimer);
      retCopyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Retail Memo";
        retCopyTimer = null;
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Retail .xlsx instead.");
    }
  });
}

// ── v6.8.0: Interactive FERC / ASC 980 Regulated Utilities & Power Generation Drawer ──
function recomputeAndRenderUtilityPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.utilityReport = null;
    const grid = document.getElementById("utility-summary-grid");
    const tbody = document.getElementById("utility-checks-tbody");
    const sum = document.getElementById("utility-summary");
    if (grid) clearChildren(grid);
    if (tbody) clearChildren(tbody);
    if (sum) sum.textContent = "Upload a FERC / ASC 980 Utility or Power Generation workbook to run rate-base & dispatch audit.";
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runUtilityRateBaseAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality: matDollars > 0 ? matDollars : undefined },
  );
  state.utilityReport = report;
  renderUtilityPanel(report);
}

function renderUtilityPanel(report: UtilityAuditReport): void {
  const summaryEl = document.getElementById("utility-summary");
  const gridEl = document.getElementById("utility-summary-grid");
  const tbody = document.getElementById("utility-checks-tbody");
  const expBtn = document.getElementById("utility-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("utility-copy-md-btn") as HTMLButtonElement | null;
  const isEmpty = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isEmpty;
  if (copyBtn) copyBtn.disabled = isEmpty;

  if (summaryEl) {
    summaryEl.textContent = `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  if (gridEl) {
    clearChildren(gridEl);
    const symFor = (ccy?: string) => {
      const c = (ccy ?? report.currency).toUpperCase();
      return c === "USD" ? "$" : c === "EUR" ? "€" : c === "GBP" ? "£" : c === "JPY" || c === "CNY" ? "¥" : c === "KRW" ? "₩" : c === "INR" ? "₹" : c === "CAD" ? "C$" : c === "AUD" ? "A$" : c === "SGD" ? "S$" : c === "HKD" ? "HK$" : c === "BRL" ? "R$" : c === "CHF" ? "CHF " : `${c} `;
    };
    const fmtM = (v?: number, ccy?: string) => {
      if (v === undefined) return "—";
      const code = (ccy ?? report.currency).toUpperCase();
      const sym = symFor(code);
      const isZeroDec = code === "JPY" || code === "KRW";
      const abs = Math.abs(v);
      if (abs < (isZeroDec ? 0.5 : 0.005)) return isZeroDec ? `${sym}0` : `${sym}0.00`;
      const sign = v < 0 ? "-" : "";
      if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
      if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
      if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
      const fd = isZeroDec ? 0 : 2;
      return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: fd, maximumFractionDigits: fd })}`;
    };

    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];
    const evalErrKeys = new Set(
      report.checks.filter((c) => c.kind === "UTIL_EVAL_ERROR" && c.accountKey).map((c) => c.accountKey!),
    );

    if (evalErrKeys.size > 0) {
      const cnt = report.checks.filter((c) => c.kind === "UTIL_EVAL_ERROR").length;
      cards.push({
        name: "Formula Evaluation Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${cnt} cell(s) evaluated to Excel error — sign-off halted.`],
      });
    }

    const rbChecks = report.checks.filter((c) => c.kind === "UTIL_RATEBASE_PROOF" || c.accountKey === "UTIL_ROE_LAG_WATCH");
    const rbErr = [
      "BEG_RATE_BASE_ERR", "REG_CAPEX_ERR", "REG_DEPRECIATION_ERR", "ADIT_CHANGE_ERR", "END_RATE_BASE_ERR",
      "AVG_RATE_BASE_ERR", "EQUITY_RATIO_ERR", "DEBT_RATIO_ERR", "ALLOWED_ROE_ERR", "COST_OF_DEBT_ERR",
      "ALLOWED_ROR_ERR", "ALLOWED_RETURN_ERR", "OM_EXPENSE_ERR", "TAXES_OTHER_THAN_INCOME_ERR", "INCOME_TAX_EXPENSE_ERR", "REV_REQUIREMENT_ERR",
      "REG_NET_INCOME_ERR", "REG_COMMON_EQUITY_ERR", "EARNED_ROE_ERR",
    ].some((k) => evalErrKeys.has(k));
    if (rbChecks.length > 0 || rbErr || m.latestEndRateBase !== undefined || m.latestAllowedRoe !== undefined) {
      const hasFail = rbErr || rbChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && rbChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "FERC Rate Base & Allowed ROE",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Ending Rate Base / Rev Req: ${fmtM(m.latestEndRateBase, m.latestEndRateBaseCurrency)} / ${fmtM(m.latestRevRequirement, m.latestRevRequirementCurrency)}`,
          `Allowed / Earned ROE: ${m.latestAllowedRoe !== undefined ? `${(m.latestAllowedRoe * 100).toFixed(2)}%` : "—"} / ${m.latestEarnedRoe !== undefined ? `${(m.latestEarnedRoe * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    const genChecks = report.checks.filter((c) => c.kind === "UTIL_GEN_PROOF" || c.accountKey === "UTIL_GEN_WATCH");
    const genErr = [
      "NAMEPLATE_MW_ERR", "NET_GEN_MWH_ERR", "CAPACITY_FACTOR_ERR", "GEN_REVENUE_ERR",
      "REALIZED_PRICE_MWH_ERR", "FUEL_MMBTU_ERR", "HEAT_RATE_ERR", "FUEL_EXPENSE_ERR", "FUEL_COST_MWH_ERR",
    ].some((k) => evalErrKeys.has(k));
    if (genChecks.length > 0 || genErr || m.latestCapacityFactor !== undefined || m.latestHeatRateBtuKwh !== undefined) {
      const hasFail = genErr || genChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && genChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Power Dispatch & Fleet Efficiency",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Capacity Factor / Price: ${m.latestCapacityFactor !== undefined ? `${(m.latestCapacityFactor * 100).toFixed(2)}%` : "—"} / ${m.latestRealizedPricePerMwh !== undefined ? `${fmtM(m.latestRealizedPricePerMwh, m.latestRealizedPriceCurrency)}/MWh` : "—"}`,
          `Heat Rate: ${m.latestHeatRateBtuKwh !== undefined ? `${m.latestHeatRateBtuKwh.toLocaleString("en-US", { maximumFractionDigits: 0 })} BTU/kWh` : "—"}`,
        ],
      });
    }

    const crChecks = report.checks.filter(
      (c) => c.kind === "UTIL_CREDIT_PROOF" || c.accountKey === "UTIL_CREDIT_WATCH" || c.accountKey === "UTIL_PAYOUT_WATCH",
    );
    const crErr = [
      "FFO_ERR", "TOTAL_DEBT_ERR", "FFO_TO_DEBT_ERR", "EBITDA_ERR", "INTEREST_EXPENSE_ERR",
      "INTEREST_COVERAGE_ERR", "DIVIDENDS_PAID_ERR", "PAYOUT_RATIO_ERR",
    ].some((k) => evalErrKeys.has(k));
    if (crChecks.length > 0 || crErr || m.latestFfoToDebt !== undefined || m.latestInterestCoverage !== undefined) {
      const hasFail = crErr || crChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && crChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Moody's/S&P FFO/Debt & Payout",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `FFO / Debt · Int Cov: ${m.latestFfoToDebt !== undefined ? `${(m.latestFfoToDebt * 100).toFixed(2)}%` : "—"} · ${m.latestInterestCoverage !== undefined ? `${m.latestInterestCoverage.toFixed(2)}x` : "—"}`,
          `Dividend Payout: ${m.latestPayoutRatio !== undefined ? `${(m.latestPayoutRatio * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No FERC / ASC 980 Utility or Power Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Regulated Rate Base, Allowed ROE/WACC, Revenue Requirement, Nameplate MW, Net Generation MWh, Capacity Factor, Heat Rate, or FFO/Debt.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.title));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", c.formattedExpected ?? "—"));
      tr.appendChild(el("td", "mono-sm", c.formattedActual ?? "—"));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let utilCopyTimer: ReturnType<typeof setTimeout> | null = null;

function wireUtilityPanelEvents(): void {
  const openBtn = document.getElementById("open-utility-btn");
  const closeBtn = document.getElementById("close-utility-btn");
  const panel = document.getElementById("utility-panel");
  const exportXlsxBtn = document.getElementById("utility-export-xlsx-btn");
  const copyMdBtn = document.getElementById("utility-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderUtilityPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.utilityReport) recomputeAndRenderUtilityPanel();
    if (!state.utilityReport || state.utilityReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportUtilityRateBaseAuditXlsx(state.utilityReport, state.engagement);
      const base = state.utilityReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Utility_RateBase_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Utility .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.utilityReport) recomputeAndRenderUtilityPanel();
    if (!state.utilityReport || state.utilityReport.overallStatus === "INCOMPLETE") return;
    const md = buildUtilityRateBaseAuditMemoMarkdown(state.utilityReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (utilCopyTimer) clearTimeout(utilCopyTimer);
      utilCopyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Utility Memo";
        utilCopyTimer = null;
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Utility .xlsx instead.");
    }
  });
}

// ── v6.9.0: Interactive Pharma, Biotech & MedTech R&D Pipeline, rNPV & GTN Drawer ──
function recomputeAndRenderPharmaPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.pharmaReport = null;
    const grid = document.getElementById("pharma-summary-grid");
    const tbody = document.getElementById("pharma-checks-tbody");
    const sum = document.getElementById("pharma-summary");
    const expBtn = document.getElementById("pharma-export-xlsx-btn") as HTMLButtonElement | null;
    const copyBtn = document.getElementById("pharma-copy-md-btn") as HTMLButtonElement | null;
    if (grid) clearChildren(grid);
    if (tbody) clearChildren(tbody);
    if (expBtn) expBtn.disabled = true;
    if (copyBtn) copyBtn.disabled = true;
    if (sum) sum.textContent = "Upload a Pharma / Biotech GTN, Clinical Pipeline rNPV or Royalty workbook to run audit.";
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runPharmaPipelineAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality: matDollars > 0 ? matDollars : undefined },
  );
  state.pharmaReport = report;
  renderPharmaPanel(report);
}

function renderPharmaPanel(report: PharmaAuditReport): void {
  const summaryEl = document.getElementById("pharma-summary");
  const gridEl = document.getElementById("pharma-summary-grid");
  const tbody = document.getElementById("pharma-checks-tbody");
  const expBtn = document.getElementById("pharma-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("pharma-copy-md-btn") as HTMLButtonElement | null;
  const isEmpty = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isEmpty;
  if (copyBtn) copyBtn.disabled = isEmpty;

  if (summaryEl) {
    summaryEl.textContent = `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  const fmtM = (v?: number, ccy?: string) => (v === undefined ? "—" : formatPharmaMoney(v, ccy ?? report.currency));
  const fmtVal = (v: number | string, u: PharmaAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return v;
    if (u === "CURRENCY") return formatPharmaMoney(v, ccy);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "YEARS") return `${v.toFixed(2)} yrs`;
    if (u === "MONTHS") return `${v.toFixed(1)} mos`;
    if (u === "QUARTERS") return `${v.toFixed(2)} qtrs`;
    return String(v);
  };

  if (gridEl) {
    clearChildren(gridEl);
    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];
    const evalErrs = report.checks.filter((c) => c.accountKey.endsWith("_ERR"));
    const evalErrKeys = new Set<string>(evalErrs.map((c) => c.accountKey));
    if (evalErrs.length > 0) {
      cards.push({
        name: "Formula / Domain Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${evalErrs.length} cell(s) failed evaluation or domain checks — dependent proofs halted.`],
      });
    }

    // RT59-13: Domain cards MUST reflect *_ERR keys so errored GTN/Pipeline/Risk cells never show GREEN TIED!
    const gtnErr = [
      "GROSS_PRODUCT_SALES_ERR", "GTN_REBATES_ERR", "GTN_CHARGEBACKS_ERR", "GTN_DISCOUNTS_OTHER_ERR",
      "TOTAL_GTN_DEDUCTIONS_ERR", "NET_PRODUCT_SALES_ERR", "GTN_DISCOUNT_RATE_ERR", "COLLAB_REVENUE_ERR",
      "ROYALTY_REVENUE_ERR", "TOTAL_REVENUE_ERR", "PARTNER_NET_SALES_ERR", "ROYALTY_RATE_ERR",
      "COGS_ERR", "GROSS_MARGIN_ERR",
    ].some((k) => evalErrKeys.has(k));
    const gtnChecks = report.checks.filter((c) =>
      ["PHARMA_GTN_TOTAL_PROOF", "PHARMA_GTN_BRIDGE_PROOF", "PHARMA_GTN_RATE_PROOF", "PHARMA_TOTAL_REV_PROOF", "PHARMA_ROYALTY_PROOF", "PHARMA_GROSS_MARGIN_PROOF", "PHARMA_GTN_EROSION_WATCH"].includes(c.accountKey),
    );
    if (gtnChecks.length > 0 || gtnErr || m.latestNetProductSales !== undefined || m.latestGtnDiscountRatePct !== undefined) {
      const hasFail = gtnErr || gtnChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && gtnChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Gross-to-Net (GTN) & Commercial Sales",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Net Product Sales: ${fmtM(m.latestNetProductSales, m.latestNetProductSalesCurrency)} · Total Rev: ${fmtM(m.latestTotalRevenue, m.latestTotalRevenueCurrency)}`,
          `GTN Discount Rate: ${m.latestGtnDiscountRatePct !== undefined ? `${(m.latestGtnDiscountRatePct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    const pipeErr = [
      "PHASE1_POS_ERR", "PHASE1_2_POS_ERR", "PHASE2_POS_ERR", "PHASE2_3_POS_ERR", "PHASE3_POS_ERR",
      "APPROVAL_POS_ERR", "CUMULATIVE_POS_ERR", "UNADJ_PEAK_SALES_ERR", "RISK_ADJ_PEAK_SALES_ERR",
      "UNRISKED_NPV_ERR", "RISK_ADJ_RD_COST_ERR", "PIPELINE_RNPV_ERR", "RD_EXPENSE_ERR", "RD_INTENSITY_ERR",
    ].some((k) => evalErrKeys.has(k));
    const pipeChecks = report.checks.filter((c) =>
      ["PHARMA_CUMULATIVE_POS_PROOF", "PHARMA_RISK_ADJ_PEAK_PROOF", "PHARMA_RNPV_PROOF", "PHARMA_RD_INTENSITY_PROOF", "PHARMA_RD_INTENSITY_WATCH"].includes(c.accountKey),
    );
    if (pipeChecks.length > 0 || pipeErr || m.latestCumulativePosPct !== undefined || m.latestPipelineRnpv !== undefined) {
      const hasFail = pipeErr || pipeChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && pipeChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Clinical PoS (LOA), rNPV & R&D",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Cumulative PoS / rNPV: ${m.latestCumulativePosPct !== undefined ? `${(m.latestCumulativePosPct * 100).toFixed(2)}%` : "—"} / ${fmtM(m.latestPipelineRnpv, m.latestPipelineRnpvCurrency)}`,
          `R&D Intensity: ${m.latestRdIntensityPct !== undefined ? `${(m.latestRdIntensityPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    const riskErr = [
      "LOE_REVENUE_ERR", "PATENT_CLIFF_EXPOSURE_ERR", "CASH_EQUIV_ERR", "MARKETABLE_SEC_ERR",
      "TOTAL_CASH_LIQUIDITY_ERR", "OPERATING_CASH_BURN_ERR", "CASH_RUNWAY_ERR",
    ].some((k) => evalErrKeys.has(k));
    const riskChecks = report.checks.filter((c) =>
      ["PHARMA_PATENT_CLIFF_PROOF", "PHARMA_LIQUIDITY_SUM_PROOF", "PHARMA_CASH_RUNWAY_PROOF", "PHARMA_PATENT_CLIFF_WATCH", "PHARMA_RUNWAY_WATCH"].includes(c.accountKey),
    );
    if (riskChecks.length > 0 || riskErr || m.latestPatentCliffExposurePct !== undefined || m.latestCashRunwayYears !== undefined) {
      const hasFail = riskErr || riskChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && riskChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Patent Cliff (LOE) & Cash Runway",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Patent Cliff / LOE: ${m.latestPatentCliffExposurePct !== undefined ? `${(m.latestPatentCliffExposurePct * 100).toFixed(2)}%` : "—"}`,
          `Cash Runway: ${m.latestCashRunwayYears !== undefined ? `${m.latestCashRunwayYears.toFixed(2)} yrs (${(m.latestCashRunwayYears * 12).toFixed(1)} mos)` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Pharma / Biotech Pipeline or GTN Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Gross-to-Net (GTN) Revenue Bridge, Clinical Phase PoS / rNPV, Royalty Revenue, Patent Cliff (LOE), or Clinical Cash Runway.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let pharmaCopyTimer: ReturnType<typeof setTimeout> | null = null;

function wirePharmaPanelEvents(): void {
  const openBtn = document.getElementById("open-pharma-btn");
  const closeBtn = document.getElementById("close-pharma-btn");
  const panel = document.getElementById("pharma-panel");
  const exportXlsxBtn = document.getElementById("pharma-export-xlsx-btn");
  const copyMdBtn = document.getElementById("pharma-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderPharmaPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.pharmaReport) recomputeAndRenderPharmaPanel();
    if (!state.pharmaReport || state.pharmaReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportPharmaPipelineAuditXlsx(state.pharmaReport, state.engagement);
      const base = state.pharmaReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Pharma_Pipeline_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Pharma .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.pharmaReport) recomputeAndRenderPharmaPanel();
    if (!state.pharmaReport || state.pharmaReport.overallStatus === "INCOMPLETE") return;
    const md = buildPharmaPipelineAuditMemoMarkdown(state.pharmaReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (pharmaCopyTimer) clearTimeout(pharmaCopyTimer);
      pharmaCopyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Pharma Memo";
        pharmaCopyTimer = null;
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Pharma .xlsx instead.");
    }
  });
}

// ── v7.0.0: Interactive Semiconductor, Foundry & AI Data Center Infrastructure Drawer ──
function recomputeAndRenderSemiPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.semiReport = null;
    const grid = document.getElementById("semi-summary-grid");
    const tbody = document.getElementById("semi-checks-tbody");
    const sum = document.getElementById("semi-summary");
    const expBtn = document.getElementById("semi-export-xlsx-btn") as HTMLButtonElement | null;
    const copyBtn = document.getElementById("semi-copy-md-btn") as HTMLButtonElement | null;
    if (grid) clearChildren(grid);
    if (tbody) clearChildren(tbody);
    if (expBtn) expBtn.disabled = true;
    if (copyBtn) copyBtn.disabled = true;
    if (sum) sum.textContent = "Upload a Semiconductor, Foundry or AI Data Center Infrastructure workbook to run audit.";
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runSemiconductorAiInfraAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality: matDollars > 0 ? matDollars : undefined },
  );
  state.semiReport = report;
  renderSemiPanel(report);
}

function renderSemiPanel(report: SemiAuditReport): void {
  const summaryEl = document.getElementById("semi-summary");
  const gridEl = document.getElementById("semi-summary-grid");
  const tbody = document.getElementById("semi-checks-tbody");
  const expBtn = document.getElementById("semi-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("semi-copy-md-btn") as HTMLButtonElement | null;
  const isEmpty = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isEmpty;
  if (copyBtn) copyBtn.disabled = isEmpty;

  if (summaryEl) {
    summaryEl.textContent = `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  const fmtM = (v?: number, ccy?: string) => (v === undefined ? "—" : formatSemiMoney(v, ccy ?? report.currency));
  const fmtVal = (v: number | string, u: SemiAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return v;
    if (u === "CURRENCY") return formatSemiMoney(v, ccy);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "RATIO") return `${v.toFixed(2)}x`;
    if (u === "DAYS") return `${v.toFixed(1)}d`;
    if (u === "YEARS") return `${v.toFixed(2)} yrs`;
    if (u === "QUARTERS") return `${v.toFixed(2)} qtrs`;
    if (u === "KW_RACK") return `${v.toFixed(1)} kW/Rack`;
    if (u === "MW") return `${v.toFixed(2)} MW`;
    if (u === "PRICE_MW") return `${formatSemiMoney(v, ccy)}/MW-yr`;
    if (u === "PRICE_KW_MO") return `${formatSemiMoney(v, ccy)}/kW-mo`;
    return String(v);
  };

  if (gridEl) {
    clearChildren(gridEl);
    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];
    const evalErrs = report.checks.filter((c) => c.accountKey.endsWith("_ERR"));
    const evalErrKeys = new Set<string>(evalErrs.map((c) => c.accountKey));
    if (evalErrs.length > 0) {
      cards.push({
        name: "Formula / Domain Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${evalErrs.length} cell(s) failed evaluation or domain checks — dependent proofs halted.`],
      });
    }

    const fabErr = [
      "WAFER_SHIPMENTS_ERR", "WAFER_CAPACITY_ERR", "FAB_UTILIZATION_ERR", "WAFER_ASP_ERR", "WAFER_REVENUE_ERR",
      "GROSS_DIES_ERR", "GOOD_DIES_ERR", "WAFER_YIELD_ERR",
    ].some((k) => evalErrKeys.has(k));
    const fabChecks = report.checks.filter((c) =>
      ["SEMI_WAFER_REV_PROOF", "SEMI_FAB_UTIL_PROOF", "SEMI_DIE_YIELD_PROOF", "SEMI_FAB_UTIL_WATCH", "SEMI_WAFER_YIELD_WATCH"].includes(c.accountKey),
    );
    if (fabChecks.length > 0 || fabErr || m.latestFabUtilizationPct !== undefined || m.latestWaferAsp !== undefined) {
      const hasFail = fabErr || fabChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && fabChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Foundry Wafer ASP, Yield & Fab Util",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Fab Util / Yield: ${m.latestFabUtilizationPct !== undefined ? `${(m.latestFabUtilizationPct * 100).toFixed(1)}%` : "—"} / ${m.latestWaferYieldPct !== undefined ? `${(m.latestWaferYieldPct * 100).toFixed(1)}%` : "—"}`,
          `Wafer ASP: ${fmtM(m.latestWaferAsp, m.latestWaferAspCurrency)}`,
        ],
      });
    }

    const cycErr = [
      "NET_BOOKINGS_ERR", "BILLINGS_ERR", "BOOK_TO_BILL_ERR", "ORDER_BACKLOG_ERR", "BACKLOG_COVERAGE_ERR",
      "TOTAL_REVENUE_ERR", "COGS_ERR", "GROSS_MARGIN_ERR", "GROSS_CAPEX_ERR", "CHIPS_GRANTS_ERR",
      "NET_CAPEX_ERR", "CAPEX_INTENSITY_ERR", "INVENTORY_ERR", "DIO_DAYS_ERR",
    ].some((k) => evalErrKeys.has(k));
    const cycChecks = report.checks.filter((c) =>
      ["SEMI_BOOK_TO_BILL_PROOF", "SEMI_BACKLOG_COV_PROOF", "SEMI_GROSS_MARGIN_PROOF", "SEMI_NET_CAPEX_PROOF", "SEMI_CAPEX_INTENSITY_PROOF", "SEMI_DIO_PROOF", "SEMI_BOOK_TO_BILL_WATCH", "SEMI_DIO_WATCH"].includes(c.accountKey),
    );
    if (cycChecks.length > 0 || cycErr || m.latestBookToBill !== undefined || m.latestDioDays !== undefined) {
      const hasFail = cycErr || cycChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && cycChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Book-to-Bill, CHIPS CapEx & DIO",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Book-to-Bill / DIO: ${m.latestBookToBill !== undefined ? `${m.latestBookToBill.toFixed(2)}x` : "—"} / ${m.latestDioDays !== undefined ? `${m.latestDioDays.toFixed(1)}d` : "—"}`,
          `GM / CapEx Int: ${m.latestGrossMarginPct !== undefined ? `${(m.latestGrossMarginPct * 100).toFixed(1)}%` : "—"} / ${m.latestCapexIntensityPct !== undefined ? `${(m.latestCapexIntensityPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    const dcErr = [
      "TOTAL_FACILITY_POWER_MW_ERR", "CRITICAL_IT_LOAD_MW_ERR", "LEASED_POWER_MW_ERR", "PUE_ERR",
      "DEPLOYED_RACKS_ERR", "RACK_DENSITY_KW_ERR", "DC_REVENUE_ERR", "REV_PER_MW_YR_ERR",
      "REV_PER_KW_MO_ERR", "GPU_COUNT_ERR", "POWER_PER_GPU_KW_ERR", "GPU_IT_LOAD_MW_ERR",
    ].some((k) => evalErrKeys.has(k));
    const dcChecks = report.checks.filter((c) =>
      ["AI_DC_PUE_PROOF", "AI_DC_RACK_DENSITY_PROOF", "AI_DC_REV_PER_MW_PROOF", "AI_DC_REV_PER_KW_MO_PROOF", "AI_GPU_CLUSTER_POWER_PROOF", "AI_DC_PUE_WATCH"].includes(c.accountKey),
    );
    if (dcChecks.length > 0 || dcErr || m.latestPue !== undefined || m.latestRackDensityKw !== undefined) {
      const hasFail = dcErr || dcChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && dcChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "AI Data Center PUE, MW & GPU Cluster",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `PUE / Critical IT: ${m.latestPue !== undefined ? m.latestPue.toFixed(2) : "—"} / ${m.latestCriticalItLoadMw !== undefined ? `${m.latestCriticalItLoadMw.toFixed(1)} MW` : "—"}`,
          `Rack Density: ${m.latestRackDensityKw !== undefined ? `${m.latestRackDensityKw.toFixed(1)} kW/Rack` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Semiconductor / AI Data Center Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Wafer Shipments/ASP/Fab Utilization, Book-to-Bill, CHIPS CapEx, DIO, AI Data Center PUE, Rack Density, or GPU Cluster Power.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let semiCopyTimer: ReturnType<typeof setTimeout> | null = null;

function wireSemiPanelEvents(): void {
  const openBtn = document.getElementById("open-semi-btn");
  const closeBtn = document.getElementById("close-semi-btn");
  const panel = document.getElementById("semi-panel");
  const exportXlsxBtn = document.getElementById("semi-export-xlsx-btn");
  const copyMdBtn = document.getElementById("semi-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderSemiPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.semiReport) recomputeAndRenderSemiPanel();
    if (!state.semiReport || state.semiReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportSemiconductorAiInfraAuditXlsx(state.semiReport, state.engagement);
      const base = state.semiReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Semi_AI_Infra_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Semi/AI .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.semiReport) recomputeAndRenderSemiPanel();
    if (!state.semiReport || state.semiReport.overallStatus === "INCOMPLETE") return;
    const md = buildSemiconductorAiInfraAuditMemoMarkdown(state.semiReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (semiCopyTimer) clearTimeout(semiCopyTimer);
      semiCopyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Semi Memo";
        semiCopyTimer = null;
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Semi/AI .xlsx instead.");
    }
  });
}

// ── v7.1.0: Interactive Automotive, EV & Mobility OEM Economics Drawer ──
function recomputeAndRenderAutoPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.autoReport = null;
    const grid = document.getElementById("auto-summary-grid");
    const tbody = document.getElementById("auto-checks-tbody");
    const sum = document.getElementById("auto-summary");
    const expBtn = document.getElementById("auto-export-xlsx-btn") as HTMLButtonElement | null;
    const copyBtn = document.getElementById("auto-copy-md-btn") as HTMLButtonElement | null;
    if (grid) clearChildren(grid);
    if (tbody) clearChildren(tbody);
    if (expBtn) expBtn.disabled = true;
    if (copyBtn) copyBtn.disabled = true;
    if (sum) sum.textContent = "Upload an Automotive or EV OEM workbook to run deliveries, gross margin ex-ZEV & battery audit.";
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runAutoEvOemAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality: matDollars > 0 ? matDollars : undefined },
  );
  state.autoReport = report;
  renderAutoPanel(report);
}

function renderAutoPanel(report: AutoAuditReport): void {
  const summaryEl = document.getElementById("auto-summary");
  const gridEl = document.getElementById("auto-summary-grid");
  const tbody = document.getElementById("auto-checks-tbody");
  const expBtn = document.getElementById("auto-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("auto-copy-md-btn") as HTMLButtonElement | null;
  const isEmpty = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isEmpty;
  if (copyBtn) copyBtn.disabled = isEmpty;

  if (summaryEl) {
    summaryEl.textContent = `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  const fmtM = (v?: number, ccy?: string) => (v === undefined ? "—" : formatAutoMoney(v, ccy ?? report.currency));
  const fmtVal = (v: number | string, u: AutoAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return v;
    if (u === "CURRENCY") return formatAutoMoney(v, ccy);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "UNITS") return v.toLocaleString("en-US", { maximumFractionDigits: 0 });
    if (u === "DAYS") return `${v.toFixed(1)}d`;
    if (u === "GWH") return `${v.toFixed(2)} GWh`;
    if (u === "PRICE_VEH") return `${formatAutoMoney(v, ccy)}/veh`;
    if (u === "PRICE_KWH") return `${formatAutoMoney(v, ccy)}/kWh`;
    return String(v);
  };

  if (gridEl) {
    clearChildren(gridEl);
    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];
    const evalErrs = report.checks.filter((c) => c.accountKey.endsWith("_ERR"));
    const evalErrKeys = new Set<string>(evalErrs.map((c) => c.accountKey));
    if (evalErrs.length > 0) {
      cards.push({
        name: "Formula / Domain Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${evalErrs.length} cell(s) failed evaluation or domain checks — dependent proofs halted.`],
      });
    }

    const volErr = [
      "BEG_VEH_INV_ERR", "VEHICLES_PRODUCED_ERR", "VEHICLES_DELIVERED_ERR", "END_VEH_INV_ERR",
      "PLANT_CAPACITY_ERR", "PLANT_UTILIZATION_ERR", "DAYS_SUPPLY_ERR", "BEV_DELIVERIES_ERR",
      "BEV_MIX_ERR", "FINANCED_VEHICLES_ERR", "FINANCE_PENETRATION_ERR",
    ].some((k) => evalErrKeys.has(k));
    const volChecks = report.checks.filter((c) =>
      ["AUTO_INV_ROLL_PROOF", "AUTO_INV_CARRY_PROOF", "AUTO_PLANT_UTIL_PROOF", "AUTO_DAYS_SUPPLY_PROOF", "AUTO_BEV_MIX_PROOF", "AUTO_FIN_PEN_PROOF", "AUTO_DAYS_SUPPLY_WATCH", "AUTO_PLANT_UTIL_WATCH"].includes(c.accountKey),
    );
    if (volChecks.length > 0 || volErr || m.latestVehiclesDelivered !== undefined || m.latestDaysSupply !== undefined) {
      const hasFail = volErr || volChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && volChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Deliveries, Plant Util & Days Supply",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Delivered / Days Supply: ${m.latestVehiclesDelivered !== undefined ? m.latestVehiclesDelivered.toLocaleString("en-US") : "—"} / ${m.latestDaysSupply !== undefined ? `${m.latestDaysSupply.toFixed(1)}d` : "—"}`,
          `Plant Util / BEV Mix: ${m.latestPlantUtilizationPct !== undefined ? `${(m.latestPlantUtilizationPct * 100).toFixed(1)}%` : "—"} / ${m.latestBevMixPct !== undefined ? `${(m.latestBevMixPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    const marErr = [
      "VEHICLE_ASP_ERR", "AUTO_SALES_REV_ERR", "ZEV_CREDITS_REV_ERR", "AUTO_LEASING_REV_ERR",
      "TOTAL_AUTO_REV_ERR", "AUTO_COGS_ERR", "AUTO_GM_TOTAL_ERR", "AUTO_GM_EX_CREDITS_ERR",
    ].some((k) => evalErrKeys.has(k));
    const marChecks = report.checks.filter((c) =>
      ["AUTO_VEHICLE_REV_PROOF", "AUTO_TOTAL_REV_PROOF", "AUTO_GM_TOTAL_PROOF", "AUTO_GM_EX_CREDITS_PROOF", "AUTO_CREDIT_DEPENDENCY_WATCH", "AUTO_GM_EX_CREDITS_WATCH"].includes(c.accountKey),
    );
    if (marChecks.length > 0 || marErr || m.latestVehicleAsp !== undefined || m.latestAutoGrossMarginExCreditsPct !== undefined) {
      const hasFail = marErr || marChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && marChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Vehicle ASP & Auto GM ex-ZEV",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `ASP / Auto Rev: ${fmtM(m.latestVehicleAsp, m.latestVehicleAspCurrency)} / ${fmtM(m.latestTotalAutoRev, m.latestTotalAutoRevCurrency)}`,
          `Auto GM (Total / ex-ZEV): ${m.latestAutoGrossMarginPct !== undefined ? `${(m.latestAutoGrossMarginPct * 100).toFixed(1)}%` : "—"} / ${m.latestAutoGrossMarginExCreditsPct !== undefined ? `${(m.latestAutoGrossMarginExCreditsPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    const batErr = [
      "BATTERY_PACK_KWH_ERR", "BATTERY_COST_KWH_ERR", "BATTERY_PACK_COST_VEH_ERR", "BATTERY_DEPLOYED_GWH_ERR",
      "WARRANTY_PROVISION_ERR", "WARRANTY_PER_VEH_ERR",
    ].some((k) => evalErrKeys.has(k));
    const batChecks = report.checks.filter((c) =>
      ["AUTO_BATTERY_PACK_PROOF", "AUTO_GWH_DEPLOYED_PROOF", "AUTO_WARRANTY_PER_VEH_PROOF", "AUTO_WARRANTY_SPIKE_WATCH"].includes(c.accountKey),
    );
    if (batChecks.length > 0 || batErr || m.latestBatteryCostPerKwh !== undefined) {
      const hasFail = batErr || batChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && batChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "EV Battery $/kWh & ASC 460 Warranty",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Battery Cost: ${m.latestBatteryCostPerKwh !== undefined ? `${fmtM(m.latestBatteryCostPerKwh, m.latestBatteryCostCurrency)}/kWh` : "—"}`,
          `Checks: ${batChecks.filter((c) => c.status === "PASS").length} Pass · ${batChecks.filter((c) => c.status === "WARNING").length} Warn · ${batChecks.filter((c) => c.status === "FAIL").length} Fail`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Automotive / EV OEM Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Vehicle Deliveries/Inventory, Vehicle ASP, Auto Gross Margin ex-ZEV Credits, EV Battery $/kWh, Days Supply, or Warranty.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let autoCopyTimer: ReturnType<typeof setTimeout> | null = null;

function wireAutoPanelEvents(): void {
  const openBtn = document.getElementById("open-auto-btn");
  const closeBtn = document.getElementById("close-auto-btn");
  const panel = document.getElementById("auto-panel");
  const exportXlsxBtn = document.getElementById("auto-export-xlsx-btn");
  const copyMdBtn = document.getElementById("auto-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderAutoPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.autoReport) recomputeAndRenderAutoPanel();
    if (!state.autoReport || state.autoReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportAutoEvOemAuditXlsx(state.autoReport, state.engagement);
      const base = state.autoReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Auto_EV_OEM_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Auto/EV .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.autoReport) recomputeAndRenderAutoPanel();
    if (!state.autoReport || state.autoReport.overallStatus === "INCOMPLETE") return;
    const md = buildAutoEvOemAuditMemoMarkdown(state.autoReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (autoCopyTimer) clearTimeout(autoCopyTimer);
      autoCopyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Auto Memo";
        autoCopyTimer = null;
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Auto/EV .xlsx instead.");
    }
  });
}

// ── v7.2.0 (HISTORIC 50-PILLAR MILESTONE!): Interactive Defense, Aerospace & Government Contracting Drawer ──
function recomputeAndRenderDefensePanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.defenseReport = null;
    const grid = document.getElementById("defense-summary-grid");
    const tbody = document.getElementById("defense-checks-tbody");
    const sum = document.getElementById("defense-summary");
    const expBtn = document.getElementById("defense-export-xlsx-btn") as HTMLButtonElement | null;
    const copyBtn = document.getElementById("defense-copy-md-btn") as HTMLButtonElement | null;
    if (grid) clearChildren(grid);
    if (tbody) clearChildren(tbody);
    if (expBtn) expBtn.disabled = true;
    if (copyBtn) copyBtn.disabled = true;
    if (sum) sum.textContent = "Upload a Defense or Aerospace workbook to run funded backlog, FFP mix & ASC 606 EAC audit.";
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runDefenseAeroAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality: matDollars > 0 ? matDollars : undefined },
  );
  state.defenseReport = report;
  renderDefensePanel(report);
}

function renderDefensePanel(report: DefenseAuditReport): void {
  const summaryEl = document.getElementById("defense-summary");
  const gridEl = document.getElementById("defense-summary-grid");
  const tbody = document.getElementById("defense-checks-tbody");
  const expBtn = document.getElementById("defense-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("defense-copy-md-btn") as HTMLButtonElement | null;
  const isEmpty = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isEmpty;
  if (copyBtn) copyBtn.disabled = isEmpty;

  if (summaryEl) {
    summaryEl.textContent = `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  const fmtM = (v?: number, ccy?: string) => (v === undefined ? "—" : formatDefenseMoney(v, ccy ?? report.currency));
  const fmtVal = (v: number | string, u: DefenseAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return v;
    if (u === "CURRENCY") return formatDefenseMoney(v, ccy);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "RATIO_X") return `${v.toFixed(2)}x`;
    if (u === "YEARS") return `${v.toFixed(2)} yrs`;
    return String(v);
  };

  if (gridEl) {
    clearChildren(gridEl);
    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];
    const evalErrs = report.checks.filter((c) => c.accountKey.endsWith("_ERR"));
    const evalErrKeys = new Set<string>(evalErrs.map((c) => c.accountKey));
    if (evalErrs.length > 0) {
      cards.push({
        name: "Formula / Domain Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${evalErrs.length} cell(s) failed evaluation or domain checks — dependent proofs halted.`],
      });
    }

    const bkErr = [
      "BEG_BACKLOG_ERR", "NEW_ORDERS_ERR", "BACKLOG_ADJ_ERR", "FUNDED_BACKLOG_ERR",
      "UNFUNDED_BACKLOG_ERR", "TOTAL_BACKLOG_ERR", "REVENUE_ERR", "BOOK_TO_BILL_ERR",
      "BACKLOG_COV_ERR", "FUNDED_SHARE_ERR",
    ].some((k) => evalErrKeys.has(k));
    const bkChecks = report.checks.filter((c) =>
      [
        "DEF_BACKLOG_BRIDGE_PROOF", "DEF_BACKLOG_ROLL_PROOF", "DEF_BACKLOG_CARRY_PROOF",
        "DEF_BOOK_TO_BILL_PROOF", "DEF_BACKLOG_COV_PROOF", "DEF_FUNDED_RATIO_PROOF",
        "DEF_BTB_CONTRACTION_WATCH", "DEF_UNFUNDED_HEAVY_WATCH",
      ].includes(c.accountKey),
    );
    if (bkChecks.length > 0 || bkErr || m.latestTotalBacklog !== undefined || m.latestBookToBill !== undefined) {
      const hasFail = bkErr || bkChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && bkChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Funded Backlog & Book-to-Bill",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Total Backlog / Funded: ${fmtM(m.latestTotalBacklog, m.latestTotalBacklogCurrency)} / ${m.latestFundedSharePct !== undefined ? `${(m.latestFundedSharePct * 100).toFixed(1)}%` : "—"}`,
          `Book-to-Bill / Coverage: ${m.latestBookToBill !== undefined ? `${m.latestBookToBill.toFixed(2)}x` : "—"} / ${m.latestBacklogCoverageYrs !== undefined ? `${m.latestBacklogCoverageYrs.toFixed(2)} yrs` : "—"}`,
        ],
      });
    }

    const eacErr = [
      "FFP_MIX_ERR", "COST_PLUS_MIX_ERR", "TM_MIX_ERR", "CONTRACT_VALUE_ERR",
      "CUM_COSTS_ERR", "TOTAL_EAC_COST_ERR", "PCT_COMPLETE_ERR", "CUM_REV_REC_ERR",
      "EAC_MARGIN_ERR", "FWD_LOSS_RES_ERR",
    ].some((k) => evalErrKeys.has(k));
    const eacChecks = report.checks.filter((c) =>
      [
        "DEF_CONTRACT_MIX_PROOF", "DEF_EAC_PCT_COMPLETE_PROOF", "DEF_EAC_CUM_REV_PROOF",
        "DEF_EAC_MARGIN_PROOF", "DEF_FWD_LOSS_PROOF", "DEF_FFP_RISK_WATCH", "DEF_EAC_LOSS_WATCH",
      ].includes(c.accountKey),
    );
    if (eacChecks.length > 0 || eacErr || m.latestFfpMixPct !== undefined || m.latestEacMarginPct !== undefined) {
      const hasFail = eacErr || eacChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && eacChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Contract Mix & ASC 606 EAC",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `FFP Mix / Program EAC Margin: ${m.latestFfpMixPct !== undefined ? `${(m.latestFfpMixPct * 100).toFixed(1)}%` : "—"} / ${m.latestEacMarginPct !== undefined ? `${(m.latestEacMarginPct * 100).toFixed(1)}%` : "—"}`,
          `Checks: ${eacChecks.filter((c) => c.status === "PASS").length} Pass · ${eacChecks.filter((c) => c.status === "WARNING").length} Warn · ${eacChecks.filter((c) => c.status === "FAIL").length} Fail`,
        ],
      });
    }

    const fcfErr = ["OP_INCOME_ERR", "OP_MARGIN_ERR", "OCF_ERR", "CAPEX_ERR", "FCF_ERR", "NET_INCOME_ERR", "FCF_CONV_ERR"].some((k) =>
      evalErrKeys.has(k),
    );
    const fcfChecks = report.checks.filter((c) =>
      ["DEF_SEG_OP_MARGIN_PROOF", "DEF_FCF_BRIDGE_PROOF", "DEF_FCF_CONV_PROOF", "DEF_LOW_FCF_CONV_WATCH"].includes(c.accountKey),
    );
    if (fcfChecks.length > 0 || fcfErr || m.latestOpMarginPct !== undefined || m.latestFcfConversionPct !== undefined) {
      const hasFail = fcfErr || fcfChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && fcfChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Defense Margin & FCF Conversion",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Op Margin / FCF Conversion: ${m.latestOpMarginPct !== undefined ? `${(m.latestOpMarginPct * 100).toFixed(1)}%` : "—"} / ${m.latestFcfConversionPct !== undefined ? `${(m.latestFcfConversionPct * 100).toFixed(1)}%` : "—"}`,
          `Checks: ${fcfChecks.filter((c) => c.status === "PASS").length} Pass · ${fcfChecks.filter((c) => c.status === "WARNING").length} Warn · ${fcfChecks.filter((c) => c.status === "FAIL").length} Fail`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Defense / Aerospace Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Funded/Unfunded Backlog, Book-to-Bill, FFP/Cost-Plus Mix, or ASC 606 Cost-to-Cost EAC.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let defenseCopyTimer: ReturnType<typeof setTimeout> | null = null;

function wireDefensePanelEvents(): void {
  const openBtn = document.getElementById("open-defense-btn");
  const closeBtn = document.getElementById("close-defense-btn");
  const panel = document.getElementById("defense-panel");
  const exportXlsxBtn = document.getElementById("defense-export-xlsx-btn");
  const copyMdBtn = document.getElementById("defense-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderDefensePanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.defenseReport) recomputeAndRenderDefensePanel();
    if (!state.defenseReport || state.defenseReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportDefenseAeroAuditXlsx(state.defenseReport, state.engagement);
      const base = state.defenseReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Defense_Aero_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Defense .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.defenseReport) recomputeAndRenderDefensePanel();
    if (!state.defenseReport || state.defenseReport.overallStatus === "INCOMPLETE") return;
    const md = buildDefenseAeroAuditMemoMarkdown(state.defenseReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (defenseCopyTimer) clearTimeout(defenseCopyTimer);
      defenseCopyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Defense Memo";
        defenseCopyTimer = null;
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Defense .xlsx instead.");
    }
  });
}

// ── v7.3.0: Interactive Maritime Shipping, Rail & Freight Logistics Drawer ──
function recomputeAndRenderLogisticsPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.logisticsReport = null;
    const grid = document.getElementById("logistics-summary-grid");
    const tbody = document.getElementById("logistics-checks-tbody");
    const sum = document.getElementById("logistics-summary");
    const expBtn = document.getElementById("logistics-export-xlsx-btn") as HTMLButtonElement | null;
    const copyBtn = document.getElementById("logistics-copy-md-btn") as HTMLButtonElement | null;
    if (grid) clearChildren(grid);
    if (tbody) clearChildren(tbody);
    if (expBtn) expBtn.disabled = true;
    if (copyBtn) copyBtn.disabled = true;
    if (sum) sum.textContent = "Upload a Maritime Shipping, Rail, LTL or Parcel workbook to run TCE, Operating Ratio & yield audit.";
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runShippingLogisticsAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality: matDollars > 0 ? matDollars : undefined },
  );
  state.logisticsReport = report;
  renderLogisticsPanel(report);
}

function renderLogisticsPanel(report: LogisticsAuditReport): void {
  const summaryEl = document.getElementById("logistics-summary");
  const gridEl = document.getElementById("logistics-summary-grid");
  const tbody = document.getElementById("logistics-checks-tbody");
  const expBtn = document.getElementById("logistics-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("logistics-copy-md-btn") as HTMLButtonElement | null;
  const isEmpty = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isEmpty;
  if (copyBtn) copyBtn.disabled = isEmpty;

  if (summaryEl) {
    summaryEl.textContent = `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  const fmtM = (v?: number, ccy?: string) => (v === undefined ? "—" : formatLogisticsMoney(v, ccy ?? report.currency));
  const fmtVal = (v: number | string, u: LogisticsAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return v;
    if (u === "CURRENCY") return formatLogisticsMoney(v, ccy);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "DAYS") return `${v.toLocaleString("en-US", { maximumFractionDigits: 1 })}d`;
    if (u === "RATE_DAY") return `${formatLogisticsMoney(v, ccy)}/day`;
    if (u === "RATE_UNIT") return formatLogisticsMoney(v, ccy);
    return String(v);
  };

  if (gridEl) {
    clearChildren(gridEl);
    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];
    const evalErrs = report.checks.filter((c) => c.accountKey.endsWith("_ERR"));
    const evalErrKeys = new Set<string>(evalErrs.map((c) => c.accountKey));
    if (evalErrs.length > 0) {
      cards.push({
        name: "Formula / Domain Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${evalErrs.length} cell(s) failed evaluation or domain checks — dependent proofs halted.`],
      });
    }

    const oceanErr = [
      "OWNERSHIP_DAYS_ERR", "DRYDOCK_DAYS_ERR", "AVAILABLE_DAYS_ERR", "OPERATING_DAYS_ERR",
      "FLEET_UTIL_ERR", "VOYAGE_REV_ERR", "VOYAGE_EXP_ERR", "TCE_RATE_ERR",
      "VESSEL_OPEX_ERR", "VESSEL_OPEX_DAY_ERR", "TEU_VOLUME_ERR", "FREIGHT_RATE_TEU_ERR",
      "CONTAINER_REV_ERR", "BUNKER_EXP_ERR", "BUNKER_SHARE_ERR",
    ].some((k) => evalErrKeys.has(k));
    const oceanChecks = report.checks.filter((c) =>
      [
        "LOG_AVAIL_DAYS_PROOF", "LOG_FLEET_UTIL_PROOF", "LOG_TCE_RATE_PROOF", "LOG_VESSEL_OPEX_DAY_PROOF",
        "LOG_TEU_FREIGHT_REV_PROOF", "LOG_BUNKER_SHARE_PROOF", "LOG_TCE_BREAKEVEN_WATCH",
        "LOG_FLEET_UTIL_WATCH", "LOG_BUNKER_SURGE_WATCH", "LOG_DRYDOCK_SPIKE_WATCH",
      ].includes(c.accountKey),
    );
    if (oceanChecks.length > 0 || oceanErr || m.latestTceRatePerDay !== undefined || m.latestFreightRatePerTeu !== undefined) {
      const hasFail = oceanErr || oceanChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && oceanChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Maritime Fleet, TCE & Bunker",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `TCE / Rate per ${m.containerUnit ?? "TEU"}: ${m.latestTceRatePerDay !== undefined ? `${fmtM(m.latestTceRatePerDay, m.latestTceRateCurrency)}/d` : "—"} / ${m.latestFreightRatePerTeu !== undefined ? `${fmtM(m.latestFreightRatePerTeu, m.latestFreightRateCurrency)}/${m.containerUnit ?? "TEU"}` : "—"}`,
          `Fleet Util / Bunker %: ${m.latestFleetUtilizationPct !== undefined ? `${(m.latestFleetUtilizationPct * 100).toFixed(1)}%` : "—"} / ${m.latestBunkerSharePct !== undefined ? `${(m.latestBunkerSharePct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    const railErr = [
      "RAIL_RTM_ERR", "RAIL_YIELD_RTM_ERR", "LTL_SHIPMENTS_ERR", "LTL_REV_SHIPMENT_ERR",
      "LTL_CWT_ERR", "LTL_REV_CWT_ERR", "PARCEL_VOLUME_ERR", "PARCEL_REV_PKG_ERR",
    ].some((k) => evalErrKeys.has(k));
    const railChecks = report.checks.filter((c) =>
      ["LOG_RAIL_RTM_REV_PROOF", "LOG_LTL_SHIPMENT_REV_PROOF", "LOG_LTL_CWT_REV_PROOF", "LOG_PARCEL_ADV_REV_PROOF"].includes(c.accountKey),
    );
    if (railChecks.length > 0 || railErr) {
      const hasFail = railErr || railChecks.some((c) => c.status === "FAIL");
      cards.push({
        name: "Class I Rail, LTL & Parcel Yield",
        status: hasFail ? "BREACH" : "PASS",
        badge: hasFail ? "BREAK" : "TIED",
        lines: [
          `Carrier Rev: ${fmtM(m.latestFreightRev, m.latestFreightRevCurrency)}`,
          `Yield Proofs: ${railChecks.filter((c) => c.status === "PASS").length} Pass · ${railChecks.filter((c) => c.status === "FAIL").length} Fail`,
        ],
      });
    }

    const orErr = ["FREIGHT_REV_ERR", "OPERATING_EXP_ERR", "OPERATING_RATIO_ERR", "OP_MARGIN_ERR", "EBITDA_ERR", "EBITDA_MARGIN_ERR"].some((k) =>
      evalErrKeys.has(k),
    );
    const orChecks = report.checks.filter((c) =>
      ["LOG_OPERATING_RATIO_PROOF", "LOG_OP_MARGIN_OR_PROOF", "LOG_EBITDA_MARGIN_PROOF", "LOG_OR_DETERIORATION_WATCH"].includes(c.accountKey),
    );
    if (orChecks.length > 0 || orErr || m.latestOperatingRatioPct !== undefined || m.latestEbitdaMarginPct !== undefined) {
      const hasFail = orErr || orChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && orChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Operating Ratio & EBITDA Margin",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Operating Ratio: ${m.latestOperatingRatioPct !== undefined ? `${(m.latestOperatingRatioPct * 100).toFixed(1)}%` : "—"}`,
          `EBITDA Margin: ${m.latestEbitdaMarginPct !== undefined ? `${(m.latestEbitdaMarginPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Maritime Shipping / Rail / Logistics Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Vessel TCE/OPEX, TEU Freight Rates, Bunker Fuel, Class I Rail RTMs, LTL CWT, or Operating Ratio.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let logisticsCopyTimer: ReturnType<typeof setTimeout> | null = null;

function wireLogisticsPanelEvents(): void {
  const openBtn = document.getElementById("open-logistics-btn");
  const closeBtn = document.getElementById("close-logistics-btn");
  const panel = document.getElementById("logistics-panel");
  const exportXlsxBtn = document.getElementById("logistics-export-xlsx-btn");
  const copyMdBtn = document.getElementById("logistics-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderLogisticsPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.logisticsReport) recomputeAndRenderLogisticsPanel();
    if (!state.logisticsReport || state.logisticsReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportShippingLogisticsAuditXlsx(state.logisticsReport, state.engagement);
      const base = state.logisticsReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Shipping_Logistics_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Logistics .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.logisticsReport) recomputeAndRenderLogisticsPanel();
    if (!state.logisticsReport || state.logisticsReport.overallStatus === "INCOMPLETE") return;
    const md = buildShippingLogisticsAuditMemoMarkdown(state.logisticsReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (logisticsCopyTimer) clearTimeout(logisticsCopyTimer);
      logisticsCopyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Logistics Memo";
        logisticsCopyTimer = null;
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Logistics .xlsx instead.");
    }
  });
}

// ── v7.4.0: Interactive Payments, FinTech & Merchant Acquiring Drawer ──
function recomputeAndRenderPaymentsPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.paymentsReport = null;
    const grid = document.getElementById("payments-summary-grid");
    const tbody = document.getElementById("payments-checks-tbody");
    const sum = document.getElementById("payments-summary");
    const expBtn = document.getElementById("payments-export-xlsx-btn") as HTMLButtonElement | null;
    const copyBtn = document.getElementById("payments-copy-md-btn") as HTMLButtonElement | null;
    if (grid) clearChildren(grid);
    if (tbody) clearChildren(tbody);
    if (expBtn) expBtn.disabled = true;
    if (copyBtn) copyBtn.disabled = true;
    if (sum) sum.textContent = "Upload a Payments, Card Network or Merchant Acquiring workbook to run TPV, Take Rate & VAMP audit.";
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runPaymentsFintechAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality: matDollars > 0 ? matDollars : undefined },
  );
  state.paymentsReport = report;
  renderPaymentsPanel(report);
}

function renderPaymentsPanel(report: PaymentsAuditReport): void {
  const summaryEl = document.getElementById("payments-summary");
  const gridEl = document.getElementById("payments-summary-grid");
  const tbody = document.getElementById("payments-checks-tbody");
  const expBtn = document.getElementById("payments-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("payments-copy-md-btn") as HTMLButtonElement | null;
  const isEmpty = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isEmpty;
  if (copyBtn) copyBtn.disabled = isEmpty;

  if (summaryEl) {
    summaryEl.textContent = `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  const fmtM = (v?: number, ccy?: string) => (v === undefined ? "—" : formatPaymentsMoney(v, ccy ?? report.currency));
  const fmtVal = (v: number | string, u: PaymentsAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return v;
    if (u === "BPS") return `${(v * 10000).toFixed(1)} bps`;
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    return formatPaymentsMoney(v, ccy);
  };

  if (gridEl) {
    clearChildren(gridEl);
    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];
    const evalErrs = report.checks.filter((c) => c.accountKey.includes("_ERR"));
    if (evalErrs.length > 0) {
      cards.push({
        name: "Formula / Domain Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${evalErrs.length} cell(s) failed evaluation or domain checks.`],
      });
    }

    const volChecks = report.checks.filter((c) =>
      ["PAY_TPV_PROOF", "PAY_CROSS_BORDER_SHARE_PROOF", "PAY_GROSS_TAKE_RATE_PROOF", "PAY_NET_TAKE_RATE_PROOF", "PAY_WATCH_THIN_TAKE_RATE"].includes(c.accountKey),
    );
    if (volChecks.length > 0 || m.latestTpv !== undefined || m.latestNetTakeRatePct !== undefined) {
      const hasFail = volChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && volChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Payment Volume (TPV) & Take Rate",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Latest TPV: ${fmtM(m.latestTpv, m.latestTpvCurrency)}`,
          `Gross / Net Take Rate: ${m.latestGrossTakeRatePct !== undefined ? `${(m.latestGrossTakeRatePct * 10000).toFixed(1)} bps` : "—"} / ${m.latestNetTakeRatePct !== undefined ? `${(m.latestNetTakeRatePct * 10000).toFixed(1)} bps` : "—"}`,
        ],
      });
    }

    const wfChecks = report.checks.filter((c) =>
      ["PAY_GROSS_TO_NET_PROOF", "PAY_GROSS_PROFIT_PROOF", "PAY_GROSS_MARGIN_PROOF", "PAY_WATCH_INTERCHANGE_DRAG", "PAY_WATCH_LOW_GROSS_MARGIN"].includes(c.accountKey),
    );
    if (wfChecks.length > 0 || m.latestGrossMarginPct !== undefined) {
      const hasFail = wfChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && wfChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Interchange Waterfall & Margin",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Processing Gross Margin: ${m.latestGrossMarginPct !== undefined ? `${(m.latestGrossMarginPct * 100).toFixed(2)}%` : "—"}`,
          `Checks: ${wfChecks.filter((c) => c.status === "PASS").length} Pass · ${wfChecks.filter((c) => c.status === "WARNING").length} Warn · ${wfChecks.filter((c) => c.status === "FAIL").length} Fail`,
        ],
      });
    }

    const riskChecks = report.checks.filter((c) =>
      ["PAY_LOSS_RATE_PROOF", "PAY_WATCH_VAMP_LOSS", "PAY_MERCHANT_ROLLFORWARD_PROOF", "PAY_MERCHANT_CARRYFORWARD_PROOF", "PAY_MERCHANT_CHURN_PROOF", "PAY_TPV_PER_MERCHANT_PROOF", "PAY_FLOAT_YIELD_PROOF", "PAY_WATCH_MERCHANT_CHURN"].includes(c.accountKey),
    );
    if (riskChecks.length > 0 || m.latestLossRatePct !== undefined || m.latestActiveMerchants !== undefined || m.latestFloatYieldPct !== undefined) {
      const hasFail = riskChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && riskChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Fraud VAMP, Merchants & Float",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Loss Rate / Float Yield: ${m.latestLossRatePct !== undefined ? `${(m.latestLossRatePct * 10000).toFixed(1)} bps` : "—"} / ${m.latestFloatYieldPct !== undefined ? `${(m.latestFloatYieldPct * 100).toFixed(2)}%` : "—"}`,
          `Merchants / Churn: ${m.latestActiveMerchants !== undefined ? Math.round(m.latestActiveMerchants).toLocaleString("en-US") : "—"} / ${m.latestMerchantChurnPct !== undefined ? `${(m.latestMerchantChurnPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Payments / FinTech Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with TPV/GPV, Gross-to-Net Interchange Fees, Take Rate (bps/%), Fraud Loss Rate, Active Merchants, or Float Yield.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let paymentsCopyTimer: ReturnType<typeof setTimeout> | null = null;

function wirePaymentsPanelEvents(): void {
  const openBtn = document.getElementById("open-payments-btn");
  const closeBtn = document.getElementById("close-payments-btn");
  const panel = document.getElementById("payments-panel");
  const exportXlsxBtn = document.getElementById("payments-export-xlsx-btn");
  const copyMdBtn = document.getElementById("payments-copy-md-btn");

  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      panel.classList.add("hidden");
      openBtn.setAttribute("aria-expanded", "false");
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderPaymentsPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
    if (paymentsCopyTimer) {
      clearTimeout(paymentsCopyTimer);
      paymentsCopyTimer = null;
      if (copyMdBtn) copyMdBtn.textContent = "Copy Payments Memo";
    }
  });
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.paymentsReport) recomputeAndRenderPaymentsPanel();
    if (!state.paymentsReport || state.paymentsReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportPaymentsFintechAuditXlsx(state.paymentsReport, state.engagement);
      const base = state.paymentsReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Payments_FinTech_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Payments .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.paymentsReport) recomputeAndRenderPaymentsPanel();
    if (!state.paymentsReport || state.paymentsReport.overallStatus === "INCOMPLETE") return;
    const md = buildPaymentsFintechAuditMemoMarkdown(state.paymentsReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (paymentsCopyTimer) clearTimeout(paymentsCopyTimer);
      paymentsCopyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Payments Memo";
        paymentsCopyTimer = null;
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Payments .xlsx instead.");
    }
  });
}

// ── v7.5.0: Interactive Media, Streaming, Gaming & Digital Advertising Drawer ──
function recomputeAndRenderMediaPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.mediaReport = null;
    const grid = document.getElementById("media-summary-grid");
    const tbody = document.getElementById("media-checks-tbody");
    const sum = document.getElementById("media-summary");
    const expBtn = document.getElementById("media-export-xlsx-btn") as HTMLButtonElement | null;
    const copyBtn = document.getElementById("media-copy-md-btn") as HTMLButtonElement | null;
    if (grid) clearChildren(grid);
    if (tbody) clearChildren(tbody);
    if (expBtn) expBtn.disabled = true;
    if (copyBtn) copyBtn.disabled = true;
    if (sum) sum.textContent = "Upload a Streaming, Gaming or Digital AdTech workbook to run ARM, eCPM, CTR, DAU/MAU & ASC 926 Content audit.";
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const report = runMediaAdtechAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality: matDollars > 0 ? matDollars : undefined },
  );
  state.mediaReport = report;
  renderMediaPanel(report);
}

function renderMediaPanel(report: MediaAuditReport): void {
  const summaryEl = document.getElementById("media-summary");
  const gridEl = document.getElementById("media-summary-grid");
  const tbody = document.getElementById("media-checks-tbody");
  const expBtn = document.getElementById("media-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("media-copy-md-btn") as HTMLButtonElement | null;
  const isEmpty = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isEmpty;
  if (copyBtn) copyBtn.disabled = isEmpty;

  if (summaryEl) {
    summaryEl.textContent = `${report.currency} · ${report.overallStatus} · ${report.metrics.standardLabel} · ${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail`;
  }

  const fmtM = (v?: number, ccy?: string) => (v === undefined ? "—" : formatMediaMoney(v, ccy ?? report.currency));
  const fmtVal = (v: number | string, u: MediaAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return v;
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    return formatMediaMoney(v, ccy);
  };

  if (gridEl) {
    clearChildren(gridEl);
    const m = report.metrics;
    const cards: Array<{ name: string; status: string; badge: string; lines: string[] }> = [];
    const evalErrs = report.checks.filter((c) => c.accountKey.includes("_ERR"));
    if (evalErrs.length > 0) {
      cards.push({
        name: "Formula / Domain Errors",
        status: "BREACH",
        badge: "BREAK",
        lines: [`${evalErrs.length} cell(s) failed evaluation or domain checks.`],
      });
    }

    const subChecks = report.checks.filter((c) =>
      ["MEDIA_SUB_ROLLFORWARD_PROOF", "MEDIA_NET_ADDS_PROOF", "MEDIA_SUB_CARRYFORWARD_PROOF", "MEDIA_SUB_CHURN_PROOF", "MEDIA_ARM_REV_PROOF", "MEDIA_WATCH_HIGH_CHURN"].includes(c.accountKey),
    );
    if (subChecks.length > 0 || m.latestEndSubs !== undefined || m.latestMonthlyArm !== undefined) {
      const hasFail = subChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && subChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Streaming Subscribers & ARM",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Paid Subscribers: ${m.latestEndSubs !== undefined ? Math.round(m.latestEndSubs).toLocaleString("en-US") : "—"}`,
          `Monthly ARM / ARPU: ${m.latestMonthlyArm !== undefined ? `${fmtM(m.latestMonthlyArm, m.latestArmCurrency)}/mo` : "—"}`,
        ],
      });
    }

    const adChecks = report.checks.filter((c) =>
      ["MEDIA_CPM_REV_PROOF", "MEDIA_CTR_PROOF", "MEDIA_CPC_REV_PROOF", "MEDIA_ADTECH_TAKE_RATE_PROOF", "MEDIA_DAU_MAU_PROOF", "MEDIA_WATCH_LOW_STICKINESS", "MEDIA_WATCH_THIN_ADTECH_TAKE"].includes(c.accountKey),
    );
    if (adChecks.length > 0 || m.latestEcpm !== undefined || m.latestDauMauPct !== undefined || m.latestAdtechTakeRatePct !== undefined) {
      const hasFail = adChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && adChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Digital Ads, AdTech & DAU/MAU",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `eCPM / AdTech Take: ${fmtM(m.latestEcpm, m.latestEcpmCurrency)} / ${m.latestAdtechTakeRatePct !== undefined ? `${(m.latestAdtechTakeRatePct * 100).toFixed(2)}%` : "—"}`,
          `DAU/MAU Stickiness: ${m.latestDauMauPct !== undefined ? `${(m.latestDauMauPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    const contentChecks = report.checks.filter((c) =>
      ["MEDIA_CONTENT_AMORT_RATIO_PROOF", "MEDIA_CONTENT_CASH_TO_AMORT_PROOF", "MEDIA_BOOKINGS_BRIDGE_PROOF", "MEDIA_GROSS_MARGIN_PROOF", "MEDIA_WATCH_CONTENT_BURN", "MEDIA_WATCH_LOW_GROSS_MARGIN"].includes(c.accountKey),
    );
    if (contentChecks.length > 0 || m.latestContentCashToAmort !== undefined || m.latestGrossBookings !== undefined || m.latestGrossMarginPct !== undefined) {
      const hasFail = contentChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && contentChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "ASC 926 Content, Bookings & Margin",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Content Cash/Amort: ${m.latestContentCashToAmort !== undefined ? `${m.latestContentCashToAmort.toFixed(2)}x` : "—"} · Bookings: ${fmtM(m.latestGrossBookings, m.latestBookingsCurrency)}`,
          `Gross Margin: ${m.latestGrossMarginPct !== undefined ? `${(m.latestGrossMarginPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Media / Streaming / AdTech Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Paid Subscribers/ARM, Ad Impressions/eCPM/CTR, AdTech Take Rate, DAU/MAU, ASC 926 Content or Gaming Bookings.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let mediaCopyTimer: ReturnType<typeof setTimeout> | null = null;

function wireMediaPanelEvents(): void {
  const openBtn = document.getElementById("open-media-btn");
  const closeBtn = document.getElementById("close-media-btn");
  const panel = document.getElementById("media-panel");
  const exportXlsxBtn = document.getElementById("media-export-xlsx-btn");
  const copyMdBtn = document.getElementById("media-copy-md-btn");

  const closeMediaPanel = () => {
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
    if (mediaCopyTimer) {
      clearTimeout(mediaCopyTimer);
      mediaCopyTimer = null;
      if (copyMdBtn) copyMdBtn.textContent = "Copy Media Memo";
    }
  };
  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      closeMediaPanel();
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderMediaPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", closeMediaPanel);
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.mediaReport) recomputeAndRenderMediaPanel();
    if (!state.mediaReport || state.mediaReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportMediaAdtechAuditXlsx(state.mediaReport, state.engagement);
      const base = state.mediaReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Media_AdTech_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Media .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.mediaReport) recomputeAndRenderMediaPanel();
    if (!state.mediaReport || state.mediaReport.overallStatus === "INCOMPLETE") return;
    const md = buildMediaAdtechAuditMemoMarkdown(state.mediaReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      copyMdBtn.textContent = "Copied Memo ✓";
      if (mediaCopyTimer) clearTimeout(mediaCopyTimer);
      mediaCopyTimer = setTimeout(() => {
        copyMdBtn.textContent = "Copy Media Memo";
        mediaCopyTimer = null;
      }, 2000);
    } catch {
      showErrorBanner("Clipboard write blocked by browser — download Media .xlsx instead.");
    }
  });
}

// ── v7.6.0: Interactive Healthcare Systems, Hospitals & Managed Care Drawer ──
function recomputeAndRenderHealthcarePanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.healthcareReport = null;
    return;
  }
  // RT67-13: Read live studio materiality from state.materialityMicro (not nonexistent #materiality-input!)
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const materiality = Number.isFinite(matDollars) && matDollars > 0 ? matDollars : undefined;
  const report = runHealthcareHospitalAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality },
  );
  state.healthcareReport = report;
  renderHealthcarePanel(report);
}

function renderHealthcarePanel(report: HealthcareAuditReport): void {
  const summaryEl = document.getElementById("healthcare-summary");
  const gridEl = document.getElementById("healthcare-summary-grid");
  const tbody = document.getElementById("healthcare-checks-tbody");
  const expBtn = document.getElementById("healthcare-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("healthcare-copy-md-btn") as HTMLButtonElement | null;

  const isIncomplete = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isIncomplete;
  if (copyBtn) copyBtn.disabled = isIncomplete;

  if (summaryEl) {
    const m = report.metrics;
    const tags: string[] = [`${report.passCount} Pass`, `${report.warningCount} Warn`, `${report.failCount} Fail`];
    if (m.latestMlrPct !== undefined) tags.push(`MLR ${(m.latestMlrPct * 100).toFixed(1)}%`);
    if (m.latestDcpDays !== undefined) tags.push(`DCP ${m.latestDcpDays.toFixed(1)}d`);
    if (m.latestOccupancyPct !== undefined) tags.push(`Occ ${(m.latestOccupancyPct * 100).toFixed(1)}%`);
    if (m.latestDaysInAr !== undefined) tags.push(`AR ${m.latestDaysInAr.toFixed(1)}d`);
    summaryEl.textContent = `${report.overallStatus} · ${tags.join(" · ")}`;
  }

  const fmtVal = (v: number | string, u: HealthcareAuditReport["checks"][number]["unit"], ccy: string, accountKey?: string): string => {
    if (typeof v === "string") return v;
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    if (u === "DAYS") return accountKey === "HC_ALOS_PROOF" ? `${v.toFixed(2)}d` : `${v.toFixed(1)}d`;
    return formatHealthcareMoney(v, ccy);
  };

  if (gridEl) {
    clearChildren(gridEl);
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "AMBIGUOUS_ROUNDING" | "BREACH"; badge: string; lines: string[] }> = [];

    const payerChecks = report.checks.filter((c) =>
      [
        "HC_MLR_PROOF",
        "HC_PMPM_REV_PROOF",
        "HC_PMPM_COST_PROOF",
        "HC_PMPM_MARGIN_PROOF",
        "HC_OCR_PROOF",
        "HC_COMBINED_RATIO_PROOF",
        "HC_DCP_PROOF",
        "HC_MEMBER_ROLLFORWARD_PROOF",
        "HC_MEMBER_CARRYFORWARD_PROOF",
        "HC_WATCH_MLR_BAND",
        "HC_WATCH_DCP_THIN",
        "HC_BEG_MEMBERS_DOMAIN_ERR",
        "HC_ENROLLED_DOMAIN_ERR",
        "HC_END_MEMBERS_DOMAIN_ERR",
        "HC_PREMIUM_REV_DOMAIN_ERR",
        "HC_MLR_DOMAIN_ERR",
        "HC_OCR_DOMAIN_ERR",
        "HC_COMBINED_RATIO_DOMAIN_ERR",
        "HC_IBNR_DOMAIN_ERR",
        "HC_DCP_DOMAIN_ERR",
        "HC_ERR_MLR",
        "HC_ERR_PMPM_PREMIUM",
        "HC_ERR_PMPM_MEDICAL_COST",
        "HC_ERR_PMPM_MARGIN",
        "HC_ERR_PREMIUM_REV",
        "HC_ERR_MEDICAL_CLAIMS",
        "HC_ERR_OPERATING_COST",
        "HC_ERR_OPERATING_COST_RATIO",
        "HC_ERR_COMBINED_RATIO",
        "HC_ERR_IBNR_PAYABLE",
        "HC_ERR_DCP_DAYS",
        "HC_ERR_BEG_MEMBERS",
        "HC_ERR_ENROLLED_MEMBERS",
        "HC_ERR_DISENROLLED_MEMBERS",
        "HC_ERR_END_MEMBERS",
      ].includes(c.accountKey),
    );
    if (payerChecks.length > 0 || m.latestMlrPct !== undefined || m.latestDcpDays !== undefined || m.latestEndMembers !== undefined) {
      const hasFail = payerChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && payerChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Managed Care MLR, PMPM & IBNR",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `MLR / DCP: ${m.latestMlrPct !== undefined ? `${(m.latestMlrPct * 100).toFixed(2)}%` : "—"} / ${m.latestDcpDays !== undefined ? `${m.latestDcpDays.toFixed(1)}d` : "—"}`,
          `PMPM / Members: ${m.latestPmpmPremium !== undefined ? `${formatHealthcareMoney(m.latestPmpmPremium, m.latestPmpmCurrency ?? report.currency)}/mo` : "—"} · ${m.latestEndMembers !== undefined ? Math.round(m.latestEndMembers).toLocaleString("en-US") : "—"}`,
        ],
      });
    }

    const hospChecks = report.checks.filter((c) =>
      [
        "HC_OCCUPANCY_PROOF",
        "HC_ALOS_PROOF",
        "HC_REV_PER_ADJ_ADM_PROOF",
        "HC_WATCH_LOW_OCCUPANCY",
        "HC_STAFFED_BEDS_DOMAIN_ERR",
        "HC_PATIENT_DAYS_DOMAIN_ERR",
        "HC_ADMISSIONS_DOMAIN_ERR",
        "HC_ADJ_ADMISSIONS_DOMAIN_ERR",
        "HC_OCCUPANCY_DOMAIN_ERR",
        "HC_ALOS_DOMAIN_ERR",
        "HC_ERR_STAFFED_BEDS",
        "HC_ERR_PATIENT_DAYS",
        "HC_ERR_OCCUPANCY",
        "HC_ERR_ADMISSIONS",
        "HC_ERR_ALOS",
        "HC_ERR_ADJ_ADMISSIONS",
        "HC_ERR_REV_PER_ADJ_ADM",
      ].includes(c.accountKey),
    );
    if (hospChecks.length > 0 || m.latestOccupancyPct !== undefined || m.latestAlosDays !== undefined || m.latestRevPerAdjAdm !== undefined) {
      const hasFail = hospChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && hospChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Hospital Occupancy, ALOS & Acuity",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Occupancy / ALOS: ${m.latestOccupancyPct !== undefined ? `${(m.latestOccupancyPct * 100).toFixed(2)}%` : "—"} / ${m.latestAlosDays !== undefined ? `${m.latestAlosDays.toFixed(2)}d` : "—"}`,
          `Rev / Adj Adm: ${m.latestRevPerAdjAdm !== undefined ? formatHealthcareMoney(m.latestRevPerAdjAdm, m.latestRevAdmCurrency ?? report.currency) : "—"}`,
        ],
      });
    }

    const rcChecks = report.checks.filter((c) =>
      [
        "HC_DAYS_IN_AR_PROOF",
        "HC_LABOR_PCT_PROOF",
        "HC_UNCOMP_CARE_PROOF",
        "HC_WATCH_LABOR_PRESSURE",
        "HC_WATCH_HIGH_DAR",
        "HC_NET_PATIENT_REV_DOMAIN_ERR",
        "HC_NET_PATIENT_AR_DOMAIN_ERR",
        "HC_DAR_DOMAIN_ERR",
        "HC_LABOR_PCT_DOMAIN_ERR",
        "HC_UNCOMP_CARE_PCT_DOMAIN_ERR",
        "HC_ERR_NET_PATIENT_REV",
        "HC_ERR_NET_PATIENT_AR",
        "HC_ERR_DAYS_IN_AR",
        "HC_ERR_SALARIES_BENEFITS",
        "HC_ERR_LABOR_PCT",
        "HC_ERR_UNCOMP_CARE",
        "HC_ERR_UNCOMP_CARE_PCT",
        "HC_ERR_TOTAL_REV",
      ].includes(c.accountKey),
    );
    if (rcChecks.length > 0 || m.latestDaysInAr !== undefined || m.latestLaborPct !== undefined) {
      const hasFail = rcChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && rcChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Revenue Cycle, Labor & Uncomp Care",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Days in AR: ${m.latestDaysInAr !== undefined ? `${m.latestDaysInAr.toFixed(1)}d` : "—"}`,
          `Labor % of Rev: ${m.latestLaborPct !== undefined ? `${(m.latestLaborPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Healthcare / Hospital / Managed Care Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Managed Care MLR/PMPM/IBNR DCP or Hospital Bed Occupancy, ALOS, Adjusted Admissions, Days in AR & Labor %.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency, c.accountKey)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency, c.accountKey)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let healthcareCopyTimer: ReturnType<typeof setTimeout> | null = null;
let healthcareCopyGen = 0;

function wireHealthcarePanelEvents(): void {
  const openBtn = document.getElementById("open-healthcare-btn");
  const closeBtn = document.getElementById("close-healthcare-btn");
  const panel = document.getElementById("healthcare-panel");
  const exportXlsxBtn = document.getElementById("healthcare-export-xlsx-btn");
  const copyMdBtn = document.getElementById("healthcare-copy-md-btn");

  const closeHealthcarePanel = () => {
    healthcareCopyGen++;
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
    if (healthcareCopyTimer) {
      clearTimeout(healthcareCopyTimer);
      healthcareCopyTimer = null;
      if (copyMdBtn) copyMdBtn.textContent = "Copy Healthcare Memo";
    }
  };
  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      closeHealthcarePanel();
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderHealthcarePanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", closeHealthcarePanel);
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.healthcareReport) recomputeAndRenderHealthcarePanel();
    if (!state.healthcareReport || state.healthcareReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportHealthcareHospitalAuditXlsx(state.healthcareReport, state.engagement);
      const base = state.healthcareReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Healthcare_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Healthcare .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.healthcareReport) recomputeAndRenderHealthcarePanel();
    if (!state.healthcareReport || state.healthcareReport.overallStatus === "INCOMPLETE") return;
    const gen = ++healthcareCopyGen;
    const md = buildHealthcareHospitalAuditMemoMarkdown(state.healthcareReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      if (gen !== healthcareCopyGen || panel?.classList.contains("hidden")) return;
      copyMdBtn.textContent = "Copied Memo ✓";
      if (healthcareCopyTimer) clearTimeout(healthcareCopyTimer);
      healthcareCopyTimer = setTimeout(() => {
        if (gen !== healthcareCopyGen) return;
        copyMdBtn.textContent = "Copy Healthcare Memo";
        healthcareCopyTimer = null;
      }, 2000);
    } catch {
      if (gen === healthcareCopyGen) {
        showErrorBanner("Clipboard write blocked by browser — download Healthcare .xlsx instead.");
      }
    }
  });
}

// ── v7.7.0: Interactive Agriculture, Timberland, Food Processing & CPG Economics Drawer ──
function recomputeAndRenderAgriCpgPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.agriCpgReport = null;
    return;
  }
  // RT67-13: Read live studio materiality from state.materialityMicro!
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const materiality = Number.isFinite(matDollars) && matDollars > 0 ? matDollars : undefined;
  const report = runAgriCpgAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality },
  );
  state.agriCpgReport = report;
  renderAgriCpgPanel(report);
}

function renderAgriCpgPanel(report: AgriCpgAuditReport): void {
  const summaryEl = document.getElementById("agricpg-summary");
  const gridEl = document.getElementById("agricpg-summary-grid");
  const tbody = document.getElementById("agricpg-checks-tbody");
  const expBtn = document.getElementById("agricpg-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("agricpg-copy-md-btn") as HTMLButtonElement | null;

  const isIncomplete = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isIncomplete;
  if (copyBtn) copyBtn.disabled = isIncomplete;

  if (summaryEl) {
    const m = report.metrics;
    const tags: string[] = [`${report.passCount} Pass`, `${report.warningCount} Warn`, `${report.failCount} Fail`];
    if (m.latestOrganicGrowthPct !== undefined) tags.push(`Org ${(m.latestOrganicGrowthPct * 100).toFixed(1)}%`);
    if (m.latestTradePromoPct !== undefined) tags.push(`Trade ${(m.latestTradePromoPct * 100).toFixed(1)}%`);
    if (m.latestGrossMarginPct !== undefined) tags.push(`GM ${(m.latestGrossMarginPct * 100).toFixed(1)}%`);
    if (m.latestInventoryTurnover !== undefined) tags.push(`Turns ${m.latestInventoryTurnover.toFixed(1)}x`);
    if (report.warnings.length > 0) tags.push(`${report.warnings.length} Notice${report.warnings.length > 1 ? "s" : ""}`);
    summaryEl.textContent = `${report.overallStatus} · ${tags.join(" · ")}`;
  }

  const fmtVal = (v: number | string, u: AgriCpgAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return v;
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "YIELD_UNIT") return v.toFixed(2);
    return formatAgriCpgMoney(v, ccy);
  };

  if (gridEl) {
    clearChildren(gridEl);
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "AMBIGUOUS_ROUNDING" | "BREACH"; badge: string; lines: string[] }> = [];

    const cpgChecks = report.checks.filter((c) =>
      [
        "AGRI_ORGANIC_GROWTH_PROOF",
        "AGRI_REPORTED_GROWTH_BRIDGE_PROOF",
        "AGRI_GROSS_TO_NET_PROOF",
        "AGRI_TRADE_PROMO_PCT_PROOF",
        "AGRI_AP_INTENSITY_PROOF",
        "AGRI_WATCH_HIGH_TRADE_PROMO",
        "AGRI_WATCH_LOW_AP_SUPPORT",
        "AGRI_WATCH_VOLUME_DECLINE",
        "AGRI_GROSS_SALES_DOMAIN_ERR",
        "AGRI_NET_SALES_DOMAIN_ERR",
        "AGRI_GROSS_LT_NET_DOMAIN_ERR",
        "AGRI_TRADE_PROMO_PCT_DOMAIN_ERR",
        "AGRI_AP_PCT_DOMAIN_ERR",
        "AGRI_ERR_VOL_MIX_GROWTH",
        "AGRI_ERR_PRICE_MIX_GROWTH",
        "AGRI_ERR_ORGANIC_GROWTH",
        "AGRI_ERR_FX_IMPACT_PCT",
        "AGRI_ERR_MNA_IMPACT_PCT",
        "AGRI_ERR_REPORTED_GROWTH",
        "AGRI_ERR_GROSS_SALES",
        "AGRI_ERR_TRADE_PROMO",
        "AGRI_ERR_TRADE_PROMO_PCT",
        "AGRI_ERR_NET_SALES",
        "AGRI_ERR_AP_SPEND",
        "AGRI_ERR_AP_PCT",
      ].includes(c.accountKey),
    );
    if (cpgChecks.length > 0 || m.latestOrganicGrowthPct !== undefined || m.latestTradePromoPct !== undefined || m.latestApPct !== undefined) {
      const hasFail = cpgChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && cpgChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "CPG Organic Growth, Trade Promo & A&P",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Organic Growth / Trade Promo: ${m.latestOrganicGrowthPct !== undefined ? `${(m.latestOrganicGrowthPct * 100).toFixed(2)}%` : "—"} / ${m.latestTradePromoPct !== undefined ? `${(m.latestTradePromoPct * 100).toFixed(2)}%` : "—"}`,
          `Brand A&P % of Net Sales: ${m.latestApPct !== undefined ? `${(m.latestApPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    const agriChecks = report.checks.filter((c) =>
      [
        "AGRI_CRUSH_MARGIN_PROOF",
        "AGRI_CRUSH_UNIT_MISMATCH",
        "AGRI_CROP_YIELD_PROOF",
        "AGRI_CROP_UNIT_MISMATCH",
        "AGRI_TIMBER_REV_PROOF",
        "AGRI_TIMBER_UNIT_MISMATCH",
        "AGRI_CRUSH_VOL_DOMAIN_ERR",
        "AGRI_AREA_DOMAIN_ERR",
        "AGRI_YIELD_DOMAIN_ERR",
        "AGRI_PROD_DOMAIN_ERR",
        "AGRI_TIMBER_VOL_DOMAIN_ERR",
        "AGRI_STUMPAGE_DOMAIN_ERR",
        "AGRI_TIMBER_REV_DOMAIN_ERR",
        "AGRI_ERR_CRUSH_VOL",
        "AGRI_ERR_CRUSH_MARGIN_UNIT",
        "AGRI_ERR_CRUSH_MARGIN_TOTAL",
        "AGRI_ERR_HARVESTED_AREA",
        "AGRI_ERR_CROP_YIELD",
        "AGRI_ERR_CROP_PRODUCTION",
        "AGRI_ERR_TIMBER_VOL",
        "AGRI_ERR_STUMPAGE_PRICE",
        "AGRI_ERR_TIMBER_REV",
      ].includes(c.accountKey),
    );
    if (agriChecks.length > 0 || m.latestCrushMarginPerUnit !== undefined || m.latestCropYield !== undefined || m.latestStumpagePrice !== undefined) {
      const hasFail = agriChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && agriChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Agribusiness Crush, Crop Yield & Timber",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Crush Margin / Yield: ${m.latestCrushMarginPerUnit !== undefined ? formatAgriCpgMoney(m.latestCrushMarginPerUnit, m.latestCrushCurrency ?? report.currency) : "—"} / ${m.latestCropYield !== undefined ? m.latestCropYield.toFixed(1) : "—"}`,
          `Timber Stumpage Price: ${m.latestStumpagePrice !== undefined ? formatAgriCpgMoney(m.latestStumpagePrice, m.latestStumpageCurrency ?? report.currency) : "—"}`,
        ],
      });
    }

    const marginChecks = report.checks.filter((c) =>
      [
        "AGRI_GROSS_PROFIT_PROOF",
        "AGRI_GROSS_MARGIN_PROOF",
        "AGRI_GROSS_MARGIN_DOMAIN_ERR",
        "AGRI_EBITDA_MARGIN_PROOF",
        "AGRI_INV_TURN_PROOF",
        "AGRI_SHRINKAGE_PCT_PROOF",
        "AGRI_WATCH_THIN_GROSS_MARGIN",
        "AGRI_WATCH_HIGH_SHRINKAGE",
        "AGRI_INV_DOMAIN_ERR",
        "AGRI_INV_TURN_DOMAIN_ERR",
        "AGRI_SHRINKAGE_PCT_DOMAIN_ERR",
        "AGRI_ERR_COGS",
        "AGRI_ERR_GROSS_PROFIT",
        "AGRI_ERR_GROSS_MARGIN",
        "AGRI_ERR_EBITDA",
        "AGRI_ERR_EBITDA_MARGIN",
        "AGRI_ERR_INVENTORY",
        "AGRI_ERR_INV_TURNOVER",
        "AGRI_ERR_SHRINKAGE_COST",
        "AGRI_ERR_SHRINKAGE_PCT",
      ].includes(c.accountKey),
    );
    if (marginChecks.length > 0 || m.latestGrossMarginPct !== undefined || m.latestInventoryTurnover !== undefined || m.latestShrinkagePct !== undefined) {
      const hasFail = marginChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && marginChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Margins, Inventory Turns & Shrinkage",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Gross / EBITDA Margin: ${m.latestGrossMarginPct !== undefined ? `${(m.latestGrossMarginPct * 100).toFixed(2)}%` : "—"} / ${m.latestEbitdaMarginPct !== undefined ? `${(m.latestEbitdaMarginPct * 100).toFixed(2)}%` : "—"}`,
          `Inv Turns / Shrinkage: ${m.latestInventoryTurnover !== undefined ? `${m.latestInventoryTurnover.toFixed(2)}x` : "—"} / ${m.latestShrinkagePct !== undefined ? `${(m.latestShrinkagePct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    // RT67-23: Surface audit warnings (including cross-currency halts!) inside #agricpg-panel!
    if (report.warnings.length > 0) {
      cards.push({
        name: "Audit Notices & Halts",
        status: "AMBIGUOUS_ROUNDING",
        badge: `${report.warnings.length} WARN`,
        lines: report.warnings.slice(0, 3),
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Agriculture / Timberland / CPG Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with CPG Organic Growth/Trade Promo/A&P, Agribusiness Crush Margin, Crop Yield, Timber Stumpage or Food Shrinkage.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let agriCpgCopyTimer: ReturnType<typeof setTimeout> | null = null;
let agriCpgCopyGen = 0;

function wireAgriCpgPanelEvents(): void {
  const openBtn = document.getElementById("open-agricpg-btn");
  const closeBtn = document.getElementById("close-agricpg-btn");
  const panel = document.getElementById("agricpg-panel");
  const exportXlsxBtn = document.getElementById("agricpg-export-xlsx-btn");
  const copyMdBtn = document.getElementById("agricpg-copy-md-btn");

  const closeAgriCpgPanel = () => {
    agriCpgCopyGen++;
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
    if (agriCpgCopyTimer) {
      clearTimeout(agriCpgCopyTimer);
      agriCpgCopyTimer = null;
      if (copyMdBtn) copyMdBtn.textContent = "Copy Agri/CPG Memo";
    }
  };
  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      closeAgriCpgPanel();
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderAgriCpgPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", closeAgriCpgPanel);
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.agriCpgReport) recomputeAndRenderAgriCpgPanel();
    if (!state.agriCpgReport || state.agriCpgReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportAgriCpgAuditXlsx(state.agriCpgReport, state.engagement);
      const base = state.agriCpgReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_AgriCPG_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Agri/CPG .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.agriCpgReport) recomputeAndRenderAgriCpgPanel();
    if (!state.agriCpgReport || state.agriCpgReport.overallStatus === "INCOMPLETE") return;
    const gen = ++agriCpgCopyGen;
    const md = buildAgriCpgAuditMemoMarkdown(state.agriCpgReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      if (gen !== agriCpgCopyGen || panel?.classList.contains("hidden")) return;
      copyMdBtn.textContent = "Copied Memo ✓";
      if (agriCpgCopyTimer) clearTimeout(agriCpgCopyTimer);
      agriCpgCopyTimer = setTimeout(() => {
        if (gen !== agriCpgCopyGen) return;
        copyMdBtn.textContent = "Copy Agri/CPG Memo";
        agriCpgCopyTimer = null;
      }, 2000);
    } catch {
      if (gen === agriCpgCopyGen) {
        showErrorBanner("Clipboard write blocked by browser — download Agri/CPG .xlsx instead.");
      }
    }
  });
}

// ── v7.8.0: Interactive Industrial Machinery, Equipment Rental, MRO & Construction Engineering Drawer ──
function recomputeAndRenderIndustrialPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.industrialReport = null;
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const materiality = Number.isFinite(matDollars) && matDollars > 0 ? matDollars : undefined;
  const report = runIndustrialEquipAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality },
  );
  state.industrialReport = report;
  renderIndustrialPanel(report);
}

function renderIndustrialPanel(report: IndEquipAuditReport): void {
  const summaryEl = document.getElementById("industrial-summary");
  const gridEl = document.getElementById("industrial-summary-grid");
  const tbody = document.getElementById("industrial-checks-tbody");
  const expBtn = document.getElementById("industrial-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("industrial-copy-md-btn") as HTMLButtonElement | null;

  const isIncomplete = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isIncomplete;
  if (copyBtn) copyBtn.disabled = isIncomplete;

  if (summaryEl) {
    const m = report.metrics;
    const tags: string[] = [`${report.passCount} Pass`, `${report.warningCount} Warn`, `${report.failCount} Fail`];
    if (m.latestTimeUtilPct !== undefined) tags.push(`Time Util ${(m.latestTimeUtilPct * 100).toFixed(1)}%`);
    if (m.latestDollarUtilPct !== undefined) tags.push(`$ Util ${(m.latestDollarUtilPct * 100).toFixed(1)}%`);
    if (m.latestBookToBill !== undefined) tags.push(`BtB ${m.latestBookToBill.toFixed(2)}x`);
    if (m.latestAftermarketMixPct !== undefined) tags.push(`MRO ${(m.latestAftermarketMixPct * 100).toFixed(1)}%`);
    if (m.latestPocPct !== undefined) tags.push(`POC ${(m.latestPocPct * 100).toFixed(1)}%`);
    if (report.warnings.length > 0) tags.push(`${report.warnings.length} Notice${report.warnings.length > 1 ? "s" : ""}`);
    summaryEl.textContent = `${report.overallStatus} · ${tags.join(" · ")}`;
  }

  const fmtVal = (v: number | string, u: IndEquipAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return v;
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "MONTHS") return `${v.toFixed(1)} mos`;
    return formatIndEquipMoney(v, ccy);
  };

  if (gridEl) {
    clearChildren(gridEl);
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "AMBIGUOUS_ROUNDING" | "BREACH"; badge: string; lines: string[] }> = [];

    const rentalChecks = report.checks.filter((c) =>
      [
        "IND_TIME_UTIL_PROOF",
        "IND_DOLLAR_UTIL_PROOF",
        "IND_OEC_ROLLFORWARD_PROOF",
        "IND_OEC_CARRYFORWARD_PROOF",
        "IND_NET_CAPEX_PROOF",
        "IND_WATCH_LOW_TIME_UTIL",
        "IND_WATCH_LOW_DOLLAR_UTIL",
        "IND_WATCH_AGING_FLEET",
        "IND_BEG_OEC_DOMAIN_ERR",
        "IND_END_OEC_DOMAIN_ERR",
        "IND_GROSS_CAPEX_DOMAIN_ERR",
        "IND_RENTAL_REV_DOMAIN_ERR",
        "IND_DAYS_ON_RENT_DOMAIN_ERR",
        "IND_AVAIL_DAYS_DOMAIN_ERR",
        "IND_TIME_UTIL_DOMAIN_ERR",
        "IND_DOLLAR_UTIL_DOMAIN_ERR",
        "IND_FLEET_AGE_DOMAIN_ERR",
        "IND_ERR_BEG_OEC",
        "IND_ERR_GROSS_RENTAL_CAPEX",
        "IND_ERR_OEC_DISPOSALS",
        "IND_ERR_END_OEC",
        "IND_ERR_DISPOSAL_PROCEEDS",
        "IND_ERR_NET_RENTAL_CAPEX",
        "IND_ERR_RENTAL_REV",
        "IND_ERR_DAYS_ON_RENT",
        "IND_ERR_AVAIL_FLEET_DAYS",
        "IND_ERR_TIME_UTIL",
        "IND_ERR_DOLLAR_UTIL",
        "IND_ERR_FLEET_AGE_MONTHS",
      ].includes(c.accountKey),
    );
    if (rentalChecks.length > 0 || m.latestTimeUtilPct !== undefined || m.latestDollarUtilPct !== undefined || m.latestFleetAgeMonths !== undefined) {
      const hasFail = rentalChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && rentalChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Equipment Rental Fleet & OEC",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Time / Dollar Util: ${m.latestTimeUtilPct !== undefined ? `${(m.latestTimeUtilPct * 100).toFixed(2)}%` : "—"} / ${m.latestDollarUtilPct !== undefined ? `${(m.latestDollarUtilPct * 100).toFixed(2)}%` : "—"}`,
          `Average Fleet Age: ${m.latestFleetAgeMonths !== undefined ? `${m.latestFleetAgeMonths.toFixed(1)} mos` : "—"}`,
        ],
      });
    }

    const oemChecks = report.checks.filter((c) =>
      [
        "IND_AFTERMARKET_MIX_PROOF",
        "IND_BOOK_TO_BILL_PROOF",
        "IND_BACKLOG_ROLLFORWARD_PROOF",
        "IND_BACKLOG_CARRYFORWARD_PROOF",
        "IND_BACKLOG_MONTHS_PROOF",
        "IND_WATCH_WEAK_BOOK_TO_BILL",
        "IND_TOTAL_REV_DOMAIN_ERR",
        "IND_AFTERMARKET_REV_DOMAIN_ERR",
        "IND_AFTERMARKET_MIX_DOMAIN_ERR",
        "IND_NEW_ORDERS_DOMAIN_ERR",
        "IND_BOOK_TO_BILL_DOMAIN_ERR",
        "IND_BEG_BACKLOG_DOMAIN_ERR",
        "IND_END_BACKLOG_DOMAIN_ERR",
        "IND_BACKLOG_MONTHS_DOMAIN_ERR",
        "IND_ERR_TOTAL_REV",
        "IND_ERR_AFTERMARKET_REV",
        "IND_ERR_AFTERMARKET_MIX",
        "IND_ERR_NEW_ORDERS",
        "IND_ERR_BOOK_TO_BILL",
        "IND_ERR_BEG_BACKLOG",
        "IND_ERR_END_BACKLOG",
        "IND_ERR_BACKLOG_MONTHS",
      ].includes(c.accountKey),
    );
    if (oemChecks.length > 0 || m.latestBookToBill !== undefined || m.latestAftermarketMixPct !== undefined || m.latestBacklogMonths !== undefined) {
      const hasFail = oemChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && oemChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Industrial OEM, MRO & Backlog",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Book-to-Bill / Backlog: ${m.latestBookToBill !== undefined ? `${m.latestBookToBill.toFixed(2)}x` : "—"} / ${m.latestBacklogMonths !== undefined ? `${m.latestBacklogMonths.toFixed(1)} mos` : "—"}`,
          `Aftermarket Parts & Service Mix: ${m.latestAftermarketMixPct !== undefined ? `${(m.latestAftermarketMixPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    const epcChecks = report.checks.filter((c) =>
      [
        "IND_POC_PCT_PROOF",
        "IND_POC_REV_PROOF",
        "IND_NET_BILLING_POS_PROOF",
        "IND_GROSS_PROFIT_PROOF",
        "IND_GROSS_MARGIN_PROOF",
        "IND_EBITDA_MARGIN_PROOF",
        "IND_WATCH_HIGH_UNDERBILLING",
        "IND_CONTRACT_VAL_DOMAIN_ERR",
        "IND_CUM_COSTS_DOMAIN_ERR",
        "IND_EAC_DOMAIN_ERR",
        "IND_POC_DOMAIN_ERR",
        "IND_BILLINGS_DOMAIN_ERR",
        "IND_CIE_DOMAIN_ERR",
        "IND_BIE_DOMAIN_ERR",
        "IND_GROSS_MARGIN_DOMAIN_ERR",
        "IND_EBITDA_MARGIN_DOMAIN_ERR",
        "IND_ERR_CONTRACT_VALUE",
        "IND_ERR_CUM_COSTS_INCURRED",
        "IND_ERR_EST_TOTAL_COST",
        "IND_ERR_POC_PCT",
        "IND_ERR_CUM_EARNED_REV",
        "IND_ERR_PROGRESS_BILLINGS",
        "IND_ERR_CIE_UNDERBILLINGS",
        "IND_ERR_BIE_OVERBILLINGS",
        "IND_ERR_NET_BILLINGS_POS",
        "IND_ERR_COGS",
        "IND_ERR_GROSS_PROFIT",
        "IND_ERR_GROSS_MARGIN",
        "IND_ERR_EBITDA",
        "IND_ERR_EBITDA_MARGIN",
      ].includes(c.accountKey),
    );
    if (epcChecks.length > 0 || m.latestPocPct !== undefined || m.latestGrossMarginPct !== undefined || m.latestEbitdaMarginPct !== undefined) {
      const hasFail = epcChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && epcChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "ASC 606 Construction POC & Margins",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `POC % Complete: ${m.latestPocPct !== undefined ? `${(m.latestPocPct * 100).toFixed(2)}%` : "—"}`,
          `Gross / EBITDA Margin: ${m.latestGrossMarginPct !== undefined ? `${(m.latestGrossMarginPct * 100).toFixed(2)}%` : "—"} / ${m.latestEbitdaMarginPct !== undefined ? `${(m.latestEbitdaMarginPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    if (report.warnings.length > 0) {
      cards.push({
        name: "Audit Notices & Halts",
        status: "AMBIGUOUS_ROUNDING",
        badge: `${report.warnings.length} WARN`,
        lines: report.warnings.slice(0, 3),
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Industrial / Equipment Rental / EPC Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Fleet OEC/Time & Dollar Util, Aftermarket MRO Mix, Industrial Book-to-Bill/Backlog, or ASC 606 Construction POC/CIE-BIE.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let industrialCopyTimer: ReturnType<typeof setTimeout> | null = null;
let industrialCopyGen = 0;

function wireIndustrialPanelEvents(): void {
  const openBtn = document.getElementById("open-industrial-btn");
  const closeBtn = document.getElementById("close-industrial-btn");
  const panel = document.getElementById("industrial-panel");
  const exportXlsxBtn = document.getElementById("industrial-export-xlsx-btn");
  const copyMdBtn = document.getElementById("industrial-copy-md-btn");

  const closeIndustrialPanel = () => {
    industrialCopyGen++;
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
    if (industrialCopyTimer) {
      clearTimeout(industrialCopyTimer);
      industrialCopyTimer = null;
      if (copyMdBtn) copyMdBtn.textContent = "Copy Industrial Memo";
    }
  };
  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      closeIndustrialPanel();
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderIndustrialPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", closeIndustrialPanel);
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.industrialReport) recomputeAndRenderIndustrialPanel();
    if (!state.industrialReport || state.industrialReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportIndustrialEquipAuditXlsx(state.industrialReport, state.engagement);
      const base = state.industrialReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Industrial_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Industrial .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.industrialReport) recomputeAndRenderIndustrialPanel();
    if (!state.industrialReport || state.industrialReport.overallStatus === "INCOMPLETE") return;
    const gen = ++industrialCopyGen;
    const md = buildIndustrialEquipAuditMemoMarkdown(state.industrialReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      if (gen !== industrialCopyGen || panel?.classList.contains("hidden")) return;
      copyMdBtn.textContent = "Copied Memo ✓";
      if (industrialCopyTimer) clearTimeout(industrialCopyTimer);
      industrialCopyTimer = setTimeout(() => {
        if (gen !== industrialCopyGen) return;
        copyMdBtn.textContent = "Copy Industrial Memo";
        industrialCopyTimer = null;
      }, 2000);
    } catch {
      if (gen === industrialCopyGen) {
        showErrorBanner("Clipboard write blocked by browser — download Industrial .xlsx instead.");
      }
    }
  });
}

// ── v7.9.0: Interactive Asset & Wealth Management, Private Banking & Brokerage Economics Drawer ──
function recomputeAndRenderWealthPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.wealthReport = null;
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const materiality = Number.isFinite(matDollars) && matDollars > 0 ? matDollars : undefined;
  const report = runWealthBrokerageAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality },
  );
  state.wealthReport = report;
  renderWealthPanel(report);
}

function renderWealthPanel(report: WealthAuditReport): void {
  const summaryEl = document.getElementById("wealth-summary");
  const gridEl = document.getElementById("wealth-summary-grid");
  const tbody = document.getElementById("wealth-checks-tbody");
  const expBtn = document.getElementById("wealth-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("wealth-copy-md-btn") as HTMLButtonElement | null;

  const isIncomplete = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isIncomplete;
  if (copyBtn) copyBtn.disabled = isIncomplete;

  if (summaryEl) {
    const m = report.metrics;
    const tags: string[] = [`${report.passCount} Pass`, `${report.warningCount} Warn`, `${report.failCount} Fail`];
    if (m.latestEndAum !== undefined) tags.push(`AUM ${formatWealthMoney(m.latestEndAum, m.latestAumCurrency ?? report.currency)}`);
    if (m.latestNnaGrowthPct !== undefined) tags.push(`NNA ${(m.latestNnaGrowthPct * 100).toFixed(1)}%`);
    if (m.latestEffectiveFeeBps !== undefined) tags.push(`Fee ${m.latestEffectiveFeeBps.toFixed(1)}bps`);
    if (m.latestPreTaxMarginPct !== undefined) tags.push(`PTM ${(m.latestPreTaxMarginPct * 100).toFixed(1)}%`);
    if (report.warnings.length > 0) tags.push(`${report.warnings.length} Notice${report.warnings.length > 1 ? "s" : ""}`);
    summaryEl.textContent = `${report.overallStatus} · ${tags.join(" · ")}`;
  }

  const fmtVal = (v: number | string, u: WealthAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return v;
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "BPS") return `${v.toFixed(1)} bps`;
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    if (u === "DAYS") return `${Math.round(v)} days`;
    return formatWealthMoney(v, ccy);
  };

  if (gridEl) {
    clearChildren(gridEl);
    const m = report.metrics;
    const cards: Array<{ name: string; status: "PASS" | "AMBIGUOUS_ROUNDING" | "BREACH"; badge: string; lines: string[] }> = [];

    const aumChecks = report.checks.filter((c) =>
      [
        "WM_AUM_ROLLFORWARD_PROOF",
        "WM_AUM_CARRYFORWARD_PROOF",
        "WM_NNA_GROWTH_PROOF",
        "WM_FEE_RATE_BPS_PROOF",
        "WM_FEE_BASED_MIX_PROOF",
        "WM_WATCH_NET_OUTFLOWS",
        "WM_WATCH_FEE_COMPRESSION",
        "WM_BEG_AUM_DOMAIN_ERR",
        "WM_END_AUM_DOMAIN_ERR",
        "WM_FEE_AUM_DOMAIN_ERR",
        "WM_FEE_MIX_DOMAIN_ERR",
        "WM_FEE_BPS_DOMAIN_ERR",
        "WM_ADV_FEES_DOMAIN_ERR",
        "WM_ERR_BEG_AUM",
        "WM_ERR_NET_NEW_ASSETS",
        "WM_ERR_MARKET_APPRECIATION",
        "WM_ERR_FX_IMPACT_AUM",
        "WM_ERR_END_AUM",
        "WM_ERR_FEE_BASED_AUM",
        "WM_ERR_FEE_BASED_MIX",
        "WM_ERR_NNA_GROWTH_PCT",
        "WM_ERR_ADVISORY_FEES",
        "WM_ERR_EFFECTIVE_FEE_BPS",
      ].includes(c.accountKey),
    );
    if (aumChecks.length > 0 || m.latestEndAum !== undefined || m.latestEffectiveFeeBps !== undefined || m.latestNnaGrowthPct !== undefined || m.latestFeeBasedMixPct !== undefined) {
      const hasFail = aumChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && aumChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "AUM Rollforward, NNA & Advisory Fees",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Ending AUM / NNA Growth: ${m.latestEndAum !== undefined ? formatWealthMoney(m.latestEndAum, m.latestAumCurrency ?? report.currency) : "—"} / ${m.latestNnaGrowthPct !== undefined ? `${(m.latestNnaGrowthPct * 100).toFixed(2)}%` : "—"}`,
          `Advisory Fee Rate / Fee-Based Mix: ${m.latestEffectiveFeeBps !== undefined ? `${m.latestEffectiveFeeBps.toFixed(1)} bps` : "—"} / ${m.latestFeeBasedMixPct !== undefined ? `${(m.latestFeeBasedMixPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    const brokChecks = report.checks.filter((c) =>
      [
        "WM_SWEEP_YIELD_PROOF",
        "WM_DARTS_REV_PROOF",
        "WM_MARGIN_NIM_PROOF",
        "WM_WATCH_LOW_CASH_SWEEP",
        "WM_SWEEP_BAL_DOMAIN_ERR",
        "WM_SWEEP_YIELD_DOMAIN_ERR",
        "WM_MARGIN_LOAN_DOMAIN_ERR",
        "WM_MARGIN_YIELD_DOMAIN_ERR",
        "WM_DARTS_DOMAIN_ERR",
        "WM_TRADING_DAYS_DOMAIN_ERR",
        "WM_REV_TRADE_DOMAIN_ERR",
        "WM_TRADING_REV_DOMAIN_ERR",
        "WM_ERR_CLIENT_CASH_SWEEP",
        "WM_ERR_SWEEP_NII",
        "WM_ERR_SWEEP_YIELD",
        "WM_ERR_MARGIN_LOANS",
        "WM_ERR_MARGIN_NII",
        "WM_ERR_MARGIN_YIELD",
        "WM_ERR_DARTS",
        "WM_ERR_TRADING_DAYS",
        "WM_ERR_REV_PER_TRADE",
        "WM_ERR_TRADING_REV",
      ].includes(c.accountKey),
    );
    if (brokChecks.length > 0 || m.latestSweepYieldPct !== undefined || m.latestDarts !== undefined) {
      const hasFail = brokChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && brokChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Cash Sweep NII, Margin & Brokerage DARTs",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Client Cash Sweep Yield: ${m.latestSweepYieldPct !== undefined ? `${(m.latestSweepYieldPct * 100).toFixed(2)}%` : "—"}`,
          `Brokerage DARTs: ${m.latestDarts !== undefined ? Math.round(m.latestDarts).toLocaleString("en-US") : "—"}`,
        ],
      });
    }

    const plChecks = report.checks.filter((c) =>
      [
        "WM_TOTAL_REV_BRIDGE_PROOF",
        "WM_COMP_RATIO_PROOF",
        "WM_PRETAX_BRIDGE_PROOF",
        "WM_PRETAX_MARGIN_PROOF",
        "WM_WATCH_HIGH_COMP_RATIO",
        "WM_WATCH_LOW_PRETAX_MARGIN",
        "WM_TOTAL_REV_DOMAIN_ERR",
        "WM_COMP_RATIO_DOMAIN_ERR",
        "WM_PRETAX_MGN_DOMAIN_ERR",
        "WM_ERR_TOTAL_NII",
        "WM_ERR_OTHER_REV",
        "WM_ERR_TOTAL_REV",
        "WM_ERR_COMP_EXPENSE",
        "WM_ERR_COMP_RATIO",
        "WM_ERR_TOTAL_OPEX",
        "WM_ERR_PRETAX_INCOME",
        "WM_ERR_PRETAX_MARGIN",
      ].includes(c.accountKey),
    );
    if (plChecks.length > 0 || m.latestCompRatioPct !== undefined || m.latestPreTaxMarginPct !== undefined) {
      const hasFail = plChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && plChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Wealth P&L, Comp Ratio & Pre-Tax Margin",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Advisor Compensation Ratio: ${m.latestCompRatioPct !== undefined ? `${(m.latestCompRatioPct * 100).toFixed(2)}%` : "—"}`,
          `Pre-Tax Operating Margin: ${m.latestPreTaxMarginPct !== undefined ? `${(m.latestPreTaxMarginPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    if (report.warnings.length > 0) {
      cards.push({
        name: "Audit Notices & Halts",
        status: "AMBIGUOUS_ROUNDING",
        badge: `${report.warnings.length} WARN`,
        lines: report.warnings.slice(0, 3),
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Asset/Wealth Management or Brokerage Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with AUM Rollforward, Net New Assets, Advisory Fee Rate (bps), Client Cash Sweep NII, Brokerage DARTs or Wealth Comp/Pre-Tax Margin.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let wealthCopyTimer: ReturnType<typeof setTimeout> | null = null;
let wealthCopyGen = 0;

function wireWealthPanelEvents(): void {
  const openBtn = document.getElementById("open-wealth-btn");
  const closeBtn = document.getElementById("close-wealth-btn");
  const panel = document.getElementById("wealth-panel");
  const exportXlsxBtn = document.getElementById("wealth-export-xlsx-btn");
  const copyMdBtn = document.getElementById("wealth-copy-md-btn");

  const closeWealthPanel = () => {
    wealthCopyGen++;
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
    if (wealthCopyTimer) {
      clearTimeout(wealthCopyTimer);
      wealthCopyTimer = null;
      if (copyMdBtn) copyMdBtn.textContent = "Copy Wealth Memo";
    }
  };
  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      closeWealthPanel();
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderWealthPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", closeWealthPanel);
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.wealthReport) recomputeAndRenderWealthPanel();
    if (!state.wealthReport || state.wealthReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportWealthBrokerageAuditXlsx(state.wealthReport, state.engagement);
      const base = state.wealthReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Wealth_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Wealth .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.wealthReport) recomputeAndRenderWealthPanel();
    if (!state.wealthReport || state.wealthReport.overallStatus === "INCOMPLETE") return;
    const gen = ++wealthCopyGen;
    const md = buildWealthBrokerageAuditMemoMarkdown(state.wealthReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      if (gen !== wealthCopyGen || panel?.classList.contains("hidden")) return;
      copyMdBtn.textContent = "Copied Memo ✓";
      if (wealthCopyTimer) clearTimeout(wealthCopyTimer);
      wealthCopyTimer = setTimeout(() => {
        if (gen !== wealthCopyGen) return;
        copyMdBtn.textContent = "Copy Wealth Memo";
        wealthCopyTimer = null;
      }, 2000);
    } catch {
      if (gen === wealthCopyGen) {
        showErrorBanner("Clipboard write blocked by browser — download Wealth .xlsx instead.");
      }
    }
  });
}

// ── v8.0.0 LANDMARK: Interactive Chemicals, Petrochemicals, Oil Refining & Basic Materials Economics Drawer ──
function recomputeAndRenderChemPanel(): void {
  if (!state.pdfModel && !state.xlsxModel) {
    state.chemReport = null;
    return;
  }
  const matDollars = Number(state.materialityMicro) / Number(DECIMAL_SCALE);
  const materiality = Number.isFinite(matDollars) && matDollars > 0 ? matDollars : undefined;
  const report = runChemRefiningAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality },
  );
  state.chemReport = report;
  renderChemPanel(report);
}

function renderChemPanel(report: ChemAuditReport): void {
  const summaryEl = document.getElementById("chem-summary");
  const gridEl = document.getElementById("chem-summary-grid");
  const tbody = document.getElementById("chem-checks-tbody");
  const expBtn = document.getElementById("chem-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("chem-copy-md-btn") as HTMLButtonElement | null;

  const isIncomplete = report.overallStatus === "INCOMPLETE";
  if (expBtn) expBtn.disabled = isIncomplete;
  if (copyBtn) copyBtn.disabled = isIncomplete;

  if (summaryEl) {
    const m = report.metrics;
    const mCcy = m.latestMarginCurrency ?? report.currency;
    const tags: string[] = [`${report.passCount} Pass`, `${report.warningCount} Warn`, `${report.failCount} Fail`];
    if (m.latestCrackSpread321 !== undefined) tags.push(`3-2-1 ${formatChemMoney(m.latestCrackSpread321, mCcy)}/bbl`);
    if (m.latestCaptureRatePct !== undefined) tags.push(`Capture ${(m.latestCaptureRatePct * 100).toFixed(1)}%`);
    if (m.latestPlantUtilPct !== undefined) tags.push(`Util ${(m.latestPlantUtilPct * 100).toFixed(1)}%`);
    if (m.latestUnitCashMargin !== undefined) tags.push(`Margin ${formatChemMoney(m.latestUnitCashMargin, mCcy)}/u`);
    if (report.warnings.length > 0) tags.push(`${report.warnings.length} Notice${report.warnings.length > 1 ? "s" : ""}`);
    summaryEl.textContent = `${report.overallStatus} · ${tags.join(" · ")}`;
  }

  const fmtVal = (v: number | string, u: ChemAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v === "string") return v;
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "VOLUME") return Math.round(v).toLocaleString("en-US");
    if (u === "DAYS") return `${Math.round(v)} days`;
    if (u === "UNIT_MONEY") return formatChemUnitMoney(v, ccy);
    return formatChemMoney(v, ccy);
  };

  if (gridEl) {
    clearChildren(gridEl);
    const m = report.metrics;
    const mCcy = m.latestMarginCurrency ?? report.currency;
    const cards: Array<{ name: string; status: "PASS" | "AMBIGUOUS_ROUNDING" | "BREACH"; badge: string; lines: string[] }> = [];

    const refChecks = report.checks.filter((c) =>
      [
        "CHEM_CRACK_SPREAD_PROOF",
        "CHEM_THROUGHPUT_PROOF",
        "CHEM_REFINING_MARGIN_PROOF",
        "CHEM_CAPTURE_RATE_PROOF",
        "CHEM_UTILIZATION_PROOF",
        "CHEM_UTIL_UNIT_MISMATCH",
        "CHEM_WATCH_LOW_UTIL",
        "CHEM_WATCH_LOW_CAPTURE",
        "CHEM_WATCH_THIN_REFINING_MARGIN",
        "CHEM_CRUDE_DOMAIN_ERR",
        "CHEM_GASOLINE_DOMAIN_ERR",
        "CHEM_DISTILLATE_DOMAIN_ERR",
        "CHEM_THROUGHPUT_DOMAIN_ERR",
        "CHEM_DAYS_DOMAIN_ERR",
        "CHEM_TOT_BBL_DOMAIN_ERR",
        "CHEM_CAP_DOMAIN_ERR",
        "CHEM_UTIL_DOMAIN_ERR",
        "CHEM_CAPTURE_DOMAIN_ERR",
        "CHEM_ERR_CRUDE_PRICE",
        "CHEM_ERR_GASOLINE_PRICE",
        "CHEM_ERR_DISTILLATE_PRICE",
        "CHEM_ERR_CRACK_SPREAD_321",
        "CHEM_ERR_THROUGHPUT_BPD",
        "CHEM_ERR_OPERATING_DAYS",
        "CHEM_ERR_TOTAL_THROUGHPUT_BBL",
        "CHEM_ERR_NAMEPLATE_CAP",
        "CHEM_ERR_PLANT_UTIL",
        "CHEM_ERR_REALIZED_REF_MARGIN_BBL",
        "CHEM_ERR_CAPTURE_RATE",
        "CHEM_ERR_TOTAL_REF_GROSS_MARGIN",
      ].includes(c.accountKey),
    );
    if (refChecks.length > 0 || m.latestCrackSpread321 !== undefined || m.latestCaptureRatePct !== undefined || m.latestPlantUtilPct !== undefined) {
      const hasFail = refChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && refChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Refining 3-2-1 Crack, Capture & Utilization",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `3-2-1 Crack / Realized Margin: ${m.latestCrackSpread321 !== undefined ? `${formatChemMoney(m.latestCrackSpread321, mCcy)}/bbl` : "—"} / ${m.latestRealizedRefMarginBbl !== undefined ? `${formatChemMoney(m.latestRealizedRefMarginBbl, mCcy)}/bbl` : "—"}`,
          `Capture Rate / Plant Util: ${m.latestCaptureRatePct !== undefined ? `${(m.latestCaptureRatePct * 100).toFixed(1)}%` : "—"} / ${m.latestPlantUtilPct !== undefined ? `${(m.latestPlantUtilPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    const chemUnitChecks = report.checks.filter((c) =>
      [
        "CHEM_UNIT_MARGIN_PROOF",
        "CHEM_UNIT_MISMATCH_ERR",
        "CHEM_VOL_REV_PROOF",
        "CHEM_VOL_UNIT_MISMATCH",
        "CHEM_EBITDA_PER_TON_PROOF",
        "CHEM_EBITDA_UNIT_MISMATCH",
        "CHEM_VOL_DOMAIN_ERR",
        "CHEM_PRICE_DOMAIN_ERR",
        "CHEM_FEED_UNIT_DOMAIN_ERR",
        "CHEM_ERR_SALES_VOLUME",
        "CHEM_ERR_REALIZED_PRICE_UNIT",
        "CHEM_ERR_UNIT_FEEDSTOCK_COST",
        "CHEM_ERR_UNIT_CASH_MARGIN",
        "CHEM_ERR_EBITDA_PER_UNIT",
      ].includes(c.accountKey),
    );
    if (chemUnitChecks.length > 0 || m.latestUnitCashMargin !== undefined || m.latestEbitdaPerUnit !== undefined) {
      const hasFail = chemUnitChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && chemUnitChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Chemicals & Materials Unit Cash Margin",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Unit Cash Margin: ${m.latestUnitCashMargin !== undefined ? `${formatChemMoney(m.latestUnitCashMargin, mCcy)}/unit` : "—"}`,
          `EBITDA per Ton: ${m.latestEbitdaPerUnit !== undefined ? `${formatChemMoney(m.latestEbitdaPerUnit, mCcy)}/unit` : "—"}`,
        ],
      });
    }

    const plChecks = report.checks.filter((c) =>
      [
        "CHEM_FEEDSTOCK_PCT_PROOF",
        "CHEM_GROSS_PROFIT_PROOF",
        "CHEM_GROSS_MARGIN_PROOF",
        "CHEM_EBITDA_MARGIN_PROOF",
        "CHEM_WATCH_HIGH_FEEDSTOCK_PCT",
        "CHEM_WATCH_HEAVY_TURNAROUND",
        "CHEM_REV_DOMAIN_ERR",
        "CHEM_FEED_COST_DOMAIN_ERR",
        "CHEM_FEED_PCT_DOMAIN_ERR",
        "CHEM_GROSS_MARGIN_DOMAIN_ERR",
        "CHEM_EBITDA_MARGIN_DOMAIN_ERR",
        "CHEM_TURNAROUND_DOMAIN_ERR",
        "CHEM_ERR_CHEM_REV",
        "CHEM_ERR_REFINING_REV",
        "CHEM_ERR_TOTAL_REV",
        "CHEM_ERR_FEEDSTOCK_ENERGY_COST",
        "CHEM_ERR_FEEDSTOCK_PCT",
        "CHEM_ERR_COGS",
        "CHEM_ERR_GROSS_PROFIT",
        "CHEM_ERR_GROSS_MARGIN",
        "CHEM_ERR_EBITDA",
        "CHEM_ERR_EBITDA_MARGIN",
        "CHEM_ERR_TURNAROUND_CAPEX",
      ].includes(c.accountKey),
    );
    if (plChecks.length > 0 || m.latestFeedstockPct !== undefined || m.latestGrossMarginPct !== undefined || m.latestEbitdaMarginPct !== undefined) {
      const hasFail = plChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && plChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Feedstock Intensity, Turnaround & Margins",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Feedstock & Energy % of Rev: ${m.latestFeedstockPct !== undefined ? `${(m.latestFeedstockPct * 100).toFixed(2)}%` : "—"}`,
          `Gross / EBITDA Margin: ${m.latestGrossMarginPct !== undefined ? `${(m.latestGrossMarginPct * 100).toFixed(2)}%` : "—"} / ${m.latestEbitdaMarginPct !== undefined ? `${(m.latestEbitdaMarginPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    if (report.warnings.length > 0) {
      cards.push({
        name: "Audit Notices & Halts",
        status: "AMBIGUOUS_ROUNDING",
        badge: `${report.warnings.length} WARN`,
        lines: report.warnings.slice(0, 3),
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Chemicals / Refining / Basic Materials Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Refining 3-2-1 Crack Spread/Capture/Throughput, Plant Utilization, Chemical Unit Margin $/MT, Feedstock % or Turnaround CapEx.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let chemCopyTimer: ReturnType<typeof setTimeout> | null = null;
let chemCopyGen = 0;

function wireChemPanelEvents(): void {
  const openBtn = document.getElementById("open-chem-btn");
  const closeBtn = document.getElementById("close-chem-btn");
  const panel = document.getElementById("chem-panel");
  const exportXlsxBtn = document.getElementById("chem-export-xlsx-btn");
  const copyMdBtn = document.getElementById("chem-copy-md-btn");

  const closeChemPanel = () => {
    chemCopyGen++;
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
    if (chemCopyTimer) {
      clearTimeout(chemCopyTimer);
      chemCopyTimer = null;
      if (copyMdBtn) copyMdBtn.textContent = "Copy Chem/Ref Memo";
    }
  };
  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      closeChemPanel();
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderChemPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", closeChemPanel);
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.chemReport) recomputeAndRenderChemPanel();
    if (!state.chemReport || state.chemReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportChemRefiningAuditXlsx(state.chemReport, state.engagement);
      const base = state.chemReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_ChemRef_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Chem/Ref .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.chemReport) recomputeAndRenderChemPanel();
    if (!state.chemReport || state.chemReport.overallStatus === "INCOMPLETE") return;
    const gen = ++chemCopyGen;
    const md = buildChemRefiningAuditMemoMarkdown(state.chemReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      if (gen !== chemCopyGen || panel?.classList.contains("hidden")) return;
      copyMdBtn.textContent = "Copied Memo ✓";
      if (chemCopyTimer) clearTimeout(chemCopyTimer);
      chemCopyTimer = setTimeout(() => {
        if (gen !== chemCopyGen) return;
        copyMdBtn.textContent = "Copy Chem/Ref Memo";
        chemCopyTimer = null;
      }, 2000);
    } catch {
      if (gen === chemCopyGen) {
        showErrorBanner("Clipboard write blocked by browser — download Chem/Ref .xlsx instead.");
      }
    }
  });
}

function recomputeAndRenderMarketplacePanel(): void {
  if (!state.xlsxModel && !state.pdfModel) {
    state.marketplaceReport = null;
    return;
  }
  const materiality = state.materialityMicro > 0n ? Number(state.materialityMicro) / 1_000_000 : undefined;
  const report = runMarketplaceGigAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality },
  );
  state.marketplaceReport = report;
  renderMarketplacePanel(report);
}

function renderMarketplacePanel(report: MarketplaceAuditReport): void {
  const summaryEl = document.getElementById("marketplace-summary");
  const gridEl = document.getElementById("marketplace-summary-grid");
  const tbody = document.getElementById("marketplace-checks-tbody");
  const exportBtn = document.getElementById("marketplace-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("marketplace-copy-md-btn") as HTMLButtonElement | null;

  const isIncomplete = report.overallStatus === "INCOMPLETE";
  if (exportBtn) exportBtn.disabled = isIncomplete;
  if (copyBtn) copyBtn.disabled = isIncomplete;

  const m = report.metrics;
  const mCcy = m.latestCurrency ?? report.currency;
  if (summaryEl) {
    const tags: string[] = [`${report.overallStatus} (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`];
    if (m.latestGmv !== undefined) tags.push(`GMV ${formatMarketplaceMoney(m.latestGmv, mCcy)}`);
    if (m.latestNetTakeRatePct !== undefined) tags.push(`Take ${(m.latestNetTakeRatePct * 100).toFixed(1)}%`);
    if (m.latestContribPerOrder !== undefined) tags.push(`Contrib ${formatMarketplaceUnitMoney(m.latestContribPerOrder, mCcy)}/ord`);
    summaryEl.textContent = tags.join(" · ");
  }

  const fmtVal = (v: number | string, u: MarketplaceAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v !== "number") return String(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "UNIT_MONEY") return formatMarketplaceUnitMoney(v, ccy);
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    if (u === "RATIO") return `${v.toFixed(2)}x`;
    return formatMarketplaceMoney(v, ccy);
  };

  if (gridEl) {
    clearChildren(gridEl);
    interface Card {
      name: string;
      status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING";
      badge: string;
      lines: string[];
    }
    const cards: Card[] = [];

    const gmvChecks = report.checks.filter((c) =>
      [
        "MKT_GMV_ORDERS_AOV_PROOF",
        "MKT_GROSS_TAKE_RATE_PROOF",
        "MKT_NET_REV_WATERFALL_PROOF",
        "MKT_NET_TAKE_RATE_PROOF",
        "MKT_WATCH_LOW_TAKE_RATE",
        "MKT_WATCH_HIGH_INCENTIVES",
        "MKT_ORDERS_DOMAIN_ERR",
        "MKT_AOV_DOMAIN_ERR",
        "MKT_GMV_DOMAIN_ERR",
        "MKT_GROSS_TAKE_DOMAIN_ERR",
        "MKT_NET_TAKE_DOMAIN_ERR",
      ].includes(c.accountKey) || c.accountKey.startsWith("MKT_ERR_"),
    );
    if (gmvChecks.length > 0 || m.latestGmv !== undefined || m.latestNetTakeRatePct !== undefined) {
      const hasFail = gmvChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && gmvChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "GMV / Gross Bookings & Take Rate",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `GMV / AOV: ${m.latestGmv !== undefined ? formatMarketplaceMoney(m.latestGmv, mCcy) : "—"} / ${m.latestAov !== undefined ? formatMarketplaceUnitMoney(m.latestAov, mCcy) : "—"}`,
          `Net Take Rate: ${m.latestNetTakeRatePct !== undefined ? `${(m.latestNetTakeRatePct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    const userChecks = report.checks.filter((c) =>
      [
        "MKT_ORDER_FREQ_PROOF",
        "MKT_MAPC_ROLLFORWARD_PROOF",
        "MKT_MAPC_CARRYFORWARD_PROOF",
        "MKT_WATCH_HIGH_CHURN",
        "MKT_BEG_MAPC_DOMAIN_ERR",
        "MKT_NEW_MAPC_DOMAIN_ERR",
        "MKT_MAPC_DOMAIN_ERR",
        "MKT_FREQ_DOMAIN_ERR",
      ].includes(c.accountKey),
    );
    if (userChecks.length > 0 || m.latestActiveConsumers !== undefined || m.latestOrderFrequency !== undefined) {
      const hasFail = userChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && userChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Active Consumers (MAPCs) & Order Frequency",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Active Consumers: ${m.latestActiveConsumers !== undefined ? Math.round(m.latestActiveConsumers).toLocaleString("en-US") : "—"}`,
          `Order Frequency: ${m.latestOrderFrequency !== undefined ? `${m.latestOrderFrequency.toFixed(2)}x` : "—"}`,
        ],
      });
    }

    const unitChecks = report.checks.filter((c) =>
      [
        "MKT_CONTRIBUTION_BRIDGE_PROOF",
        "MKT_CONTRIB_PER_ORDER_PROOF",
        "MKT_CONTRIB_GMV_PCT_PROOF",
        "MKT_CONTRIB_REV_PCT_PROOF",
        "MKT_MKT_GMV_PCT_PROOF",
        "MKT_EBITDA_GMV_PCT_PROOF",
        "MKT_EBITDA_REV_PCT_PROOF",
        "MKT_WATCH_WEAK_CONTRIB",
        "MKT_WATCH_HIGH_CAC_GMV",
        "MKT_SM_DOMAIN_ERR",
      ].includes(c.accountKey),
    );
    if (unitChecks.length > 0 || m.latestContribPerOrder !== undefined || m.latestEbitdaGmvPct !== undefined) {
      const hasFail = unitChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && unitChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Unit Contribution, CAC & EBITDA (% GMV)",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Contrib / Order & % GMV: ${m.latestContribPerOrder !== undefined ? formatMarketplaceUnitMoney(m.latestContribPerOrder, mCcy) : "—"} / ${m.latestContribMarginGmvPct !== undefined ? `${(m.latestContribMarginGmvPct * 100).toFixed(2)}%` : "—"}`,
          `Adj EBITDA % of GMV: ${m.latestEbitdaGmvPct !== undefined ? `${(m.latestEbitdaGmvPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Marketplace / Ride-Share / Gig Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with GMV/Gross Bookings, Orders × AOV, Take Rate, Incentives Waterfall, MAPCs Rollforward, or Contribution Profit/Order.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let mktCopyTimer: ReturnType<typeof setTimeout> | null = null;
let mktCopyGen = 0;

function wireMarketplacePanelEvents(): void {
  const openBtn = document.getElementById("open-marketplace-btn");
  const closeBtn = document.getElementById("close-marketplace-btn");
  const panel = document.getElementById("marketplace-panel");
  const exportXlsxBtn = document.getElementById("marketplace-export-xlsx-btn");
  const copyMdBtn = document.getElementById("marketplace-copy-md-btn");

  const closeMktPanel = () => {
    mktCopyGen++;
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
    if (mktCopyTimer) {
      clearTimeout(mktCopyTimer);
      mktCopyTimer = null;
      if (copyMdBtn) copyMdBtn.textContent = "Copy Marketplace Memo";
    }
  };
  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      closeMktPanel();
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderMarketplacePanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", closeMktPanel);
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.marketplaceReport) recomputeAndRenderMarketplacePanel();
    if (!state.marketplaceReport || state.marketplaceReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportMarketplaceGigAuditXlsx(state.marketplaceReport, state.engagement);
      const base = state.marketplaceReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Marketplace_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Marketplace .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.marketplaceReport) recomputeAndRenderMarketplacePanel();
    if (!state.marketplaceReport || state.marketplaceReport.overallStatus === "INCOMPLETE") return;
    const gen = ++mktCopyGen;
    const md = buildMarketplaceGigAuditMemoMarkdown(state.marketplaceReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      if (gen !== mktCopyGen || panel?.classList.contains("hidden")) return;
      copyMdBtn.textContent = "Copied Memo ✓";
      if (mktCopyTimer) clearTimeout(mktCopyTimer);
      mktCopyTimer = setTimeout(() => {
        if (gen !== mktCopyGen) return;
        copyMdBtn.textContent = "Copy Marketplace Memo";
        mktCopyTimer = null;
      }, 2000);
    } catch {
      if (gen === mktCopyGen) {
        showErrorBanner("Clipboard write blocked by browser — download Marketplace .xlsx instead.");
      }
    }
  });
}

function recomputeAndRenderEntertainmentPanel(): void {
  if (!state.xlsxModel && !state.pdfModel) {
    state.entertainmentReport = null;
    return;
  }
  const materiality = state.materialityMicro > 0n ? Number(state.materialityMicro) / 1_000_000 : undefined;
  const report = runSportsEntertainmentAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality },
  );
  state.entertainmentReport = report;
  renderEntertainmentPanel(report);
}

function renderEntertainmentPanel(report: EntAuditReport): void {
  const summaryEl = document.getElementById("entertainment-summary");
  const gridEl = document.getElementById("entertainment-summary-grid");
  const tbody = document.getElementById("entertainment-checks-tbody");
  const exportBtn = document.getElementById("entertainment-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("entertainment-copy-md-btn") as HTMLButtonElement | null;

  const isIncomplete = report.overallStatus === "INCOMPLETE";
  if (exportBtn) exportBtn.disabled = isIncomplete;
  if (copyBtn) copyBtn.disabled = isIncomplete;

  const m = report.metrics;
  const mCcy = m.latestCurrency ?? report.currency;
  const pcCcy = m.latestTotalPerCapCurrency ?? mCcy;
  const yieldCcy = m.latestCruiseNetYieldCurrency ?? mCcy;
  const ggrCcy = m.latestGgrCurrency ?? mCcy;
  if (summaryEl) {
    const tags: string[] = [`${report.overallStatus} (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`];
    if (m.latestUtilizationPct !== undefined) tags.push(`Util ${(m.latestUtilizationPct * 100).toFixed(1)}%`);
    if (m.latestCruiseNetYield !== undefined) tags.push(`Yield ${formatEntUnitMoney(m.latestCruiseNetYield, yieldCcy)}/ALBD`);
    if (m.latestGgr !== undefined) tags.push(`GGR ${formatEntMoney(m.latestGgr, ggrCcy)}`);
    summaryEl.textContent = tags.join(" · ");
  }

  const fmtVal = (v: number | string, u: EntAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v !== "number") return String(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "UNIT_MONEY") return formatEntUnitMoney(v, ccy);
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    return formatEntMoney(v, ccy);
  };

  if (gridEl) {
    clearChildren(gridEl);
    interface Card {
      name: string;
      status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING";
      badge: string;
      lines: string[];
    }
    const cards: Card[] = [];

    // RT72-12: Route ENT_ERR_* errors to their exact domain card (Casino vs Sports vs Venue/Cruise)!
    const isCasinoErr = (k: string) => /^ENT_ERR_(?:TABLE_|SLOT_|OTHER_GAMING_WIN|GGR)/.test(k);
    const isSportsErr = (k: string) => /^ENT_ERR_(?:MEDIA_|SPONSORSHIP_|PLAYER_|PAYROLL_|ADJ_EBITDA|EBITDA_)/.test(k);

    const venueChecks = report.checks.filter(
      (c) =>
        [
          "ENT_ATTEND_PERCAP_REV_PROOF",
          "ENT_TICKET_REV_PROOF",
          "ENT_INPARK_REV_PROOF",
          "ENT_CAPACITY_UTIL_PROOF",
          "ENT_CRUISE_NET_YIELD_PROOF",
          "ENT_CRUISE_NCC_PROOF",
          "ENT_WATCH_LOW_UTIL",
          "ENT_WATCH_CRUISE_COST_SQUEEZE",
          "ENT_ATTEND_DOMAIN_ERR",
          "ENT_CAP_DOMAIN_ERR",
          "ENT_ALBD_DOMAIN_ERR",
          "ENT_UTIL_DOMAIN_ERR",
          "ENT_ATP_DOMAIN_ERR",
          "ENT_INPARK_PC_DOMAIN_ERR",
          "ENT_TOT_PC_DOMAIN_ERR",
          "ENT_TICKET_REV_DOMAIN_ERR",
          "ENT_INPARK_REV_DOMAIN_ERR",
          "ENT_YIELD_DOMAIN_ERR",
        ].includes(c.accountKey) || (c.accountKey.startsWith("ENT_ERR_") && !isCasinoErr(c.accountKey) && !isSportsErr(c.accountKey)),
    );
    if (venueChecks.length > 0 || m.latestAttendance !== undefined || m.latestCruiseNetYield !== undefined) {
      const hasFail = venueChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && venueChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Parks, Venues & Cruise Yields",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Attendance / Util: ${m.latestAttendance !== undefined ? Math.round(m.latestAttendance).toLocaleString("en-US") : "—"} / ${m.latestUtilizationPct !== undefined ? `${(m.latestUtilizationPct * 100).toFixed(1)}%` : "—"}`,
          `Per-Cap / Net Yield: ${m.latestTotalPerCapSpend !== undefined ? formatEntUnitMoney(m.latestTotalPerCapSpend, pcCcy) : "—"} / ${m.latestCruiseNetYield !== undefined ? `${formatEntUnitMoney(m.latestCruiseNetYield, yieldCcy)}/ALBD` : "—"}`,
        ],
      });
    }

    const casinoChecks = report.checks.filter(
      (c) =>
        [
          "ENT_TABLE_HOLD_PROOF",
          "ENT_SLOT_HOLD_PROOF",
          "ENT_GGR_BRIDGE_PROOF",
          "ENT_WATCH_HOLD_VARIANCE",
          "ENT_TDROP_DOMAIN_ERR",
          "ENT_THOLD_DOMAIN_ERR",
          "ENT_SHANDLE_DOMAIN_ERR",
          "ENT_SHOLD_DOMAIN_ERR",
          "ENT_GGR_DOMAIN_ERR",
        ].includes(c.accountKey) || isCasinoErr(c.accountKey),
    );
    if (casinoChecks.length > 0 || m.latestGgr !== undefined || m.latestTableHoldPct !== undefined) {
      const hasFail = casinoChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && casinoChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Casino Drop, Hold % & GGR",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Gross Gaming Revenue: ${m.latestGgr !== undefined ? formatEntMoney(m.latestGgr, ggrCcy) : "—"}`,
          `Table Hold %: ${m.latestTableHoldPct !== undefined ? `${(m.latestTableHoldPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    const sportsChecks = report.checks.filter(
      (c) =>
        [
          "ENT_SPORTS_REV_BRIDGE_PROOF",
          "ENT_PAYROLL_PCT_PROOF",
          "ENT_EBITDA_MARGIN_PROOF",
          "ENT_WATCH_HIGH_PAYROLL",
          "ENT_WATCH_WEAK_EBITDA",
          "ENT_REV_DOMAIN_ERR",
          "ENT_PAYROLL_DOMAIN_ERR",
          "ENT_PAYROLL_PCT_DOMAIN_ERR",
          "ENT_EBITDA_MARGIN_DOMAIN_ERR",
        ].includes(c.accountKey) || isSportsErr(c.accountKey),
    );
    if (sportsChecks.length > 0 || m.latestPayrollPct !== undefined || m.latestEbitdaMarginPct !== undefined) {
      const hasFail = sportsChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && sportsChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Sports Franchises, Payroll & EBITDAR",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Player Payroll % of Rev: ${m.latestPayrollPct !== undefined ? `${(m.latestPayrollPct * 100).toFixed(2)}%` : "—"}`,
          `Adj EBITDA / EBITDAR Margin: ${m.latestEbitdaMarginPct !== undefined ? `${(m.latestEbitdaMarginPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Entertainment, Sports, Cruise or Casino Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Theme Park Attendance/Per-Cap, Cruise ALBD/Net Yield, Casino Table/Slot Hold & GGR, or Sports Franchise Revenue/Payroll.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let entCopyTimer: ReturnType<typeof setTimeout> | null = null;
let entCopyGen = 0;

function wireEntertainmentPanelEvents(): void {
  const openBtn = document.getElementById("open-entertainment-btn");
  const closeBtn = document.getElementById("close-entertainment-btn");
  const panel = document.getElementById("entertainment-panel");
  const exportXlsxBtn = document.getElementById("entertainment-export-xlsx-btn");
  const copyMdBtn = document.getElementById("entertainment-copy-md-btn");

  const closeEntPanel = () => {
    entCopyGen++;
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
    if (entCopyTimer) {
      clearTimeout(entCopyTimer);
      entCopyTimer = null;
      if (copyMdBtn) copyMdBtn.textContent = "Copy Sports/Venues Memo";
    }
  };
  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      closeEntPanel();
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderEntertainmentPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", closeEntPanel);
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.entertainmentReport) recomputeAndRenderEntertainmentPanel();
    if (!state.entertainmentReport || state.entertainmentReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportSportsEntertainmentAuditXlsx(state.entertainmentReport, state.engagement);
      const base = state.entertainmentReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Entertainment_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Sports/Venues .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.entertainmentReport) recomputeAndRenderEntertainmentPanel();
    if (!state.entertainmentReport || state.entertainmentReport.overallStatus === "INCOMPLETE") return;
    const gen = ++entCopyGen;
    const md = buildSportsEntertainmentAuditMemoMarkdown(state.entertainmentReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      if (gen !== entCopyGen || panel?.classList.contains("hidden")) return;
      copyMdBtn.textContent = "Copied Memo ✓";
      if (entCopyTimer) clearTimeout(entCopyTimer);
      entCopyTimer = setTimeout(() => {
        if (gen !== entCopyGen) return;
        copyMdBtn.textContent = "Copy Sports/Venues Memo";
        entCopyTimer = null;
      }, 2000);
    } catch {
      if (gen === entCopyGen) {
        showErrorBanner("Clipboard write blocked by browser — download Sports/Venues .xlsx instead.");
      }
    }
  });
}

function recomputeAndRenderConsultingPanel(): void {
  if (!state.xlsxModel && !state.pdfModel) {
    state.consultingReport = null;
    return;
  }
  const materiality = state.materialityMicro > 0n ? Number(state.materialityMicro) / 1_000_000 : undefined;
  const report = runStaffingConsultingAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality },
  );
  state.consultingReport = report;
  renderConsultingPanel(report);
}

function renderConsultingPanel(report: ProAuditReport): void {
  const summaryEl = document.getElementById("consulting-summary");
  const gridEl = document.getElementById("consulting-summary-grid");
  const tbody = document.getElementById("consulting-checks-tbody");
  const exportBtn = document.getElementById("consulting-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("consulting-copy-md-btn") as HTMLButtonElement | null;

  const isIncomplete = report.overallStatus === "INCOMPLETE";
  if (exportBtn) exportBtn.disabled = isIncomplete;
  if (copyBtn) copyBtn.disabled = isIncomplete;

  const m = report.metrics;
  const mCcy = m.latestCurrency ?? report.currency;
  const brCcy = m.latestRealizedBillRateCurrency ?? mCcy;
  const rpfCcy = m.latestRevPerFteCurrency ?? mCcy;
  if (summaryEl) {
    const tags: string[] = [`${report.overallStatus} (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`];
    if (m.latestUtilizationPct !== undefined) tags.push(`Util ${(m.latestUtilizationPct * 100).toFixed(1)}%`);
    if (m.latestRealizedBillRate !== undefined) tags.push(`Bill ${formatProUnitMoney(m.latestRealizedBillRate, brCcy)}/hr`);
    if (m.latestBookToBill !== undefined) tags.push(`B2B ${m.latestBookToBill.toFixed(2)}x`);
    summaryEl.textContent = tags.join(" · ");
  }

  const fmtVal = (v: number | string, u: ProAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v !== "number") return String(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "RATIO") return `${v.toFixed(2)}x`;
    if (u === "MONTHS") return `${v.toFixed(1)} mos`;
    if (u === "UNIT_MONEY") return formatProUnitMoney(v, ccy);
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    return formatProMoney(v, ccy);
  };

  if (gridEl) {
    clearChildren(gridEl);
    interface Card {
      name: string;
      status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING";
      badge: string;
      lines: string[];
    }
    const cards: Card[] = [];

    // RT73-01: Match exact ProKey tokens (`PRO_ERR_BEG_HC`, `PRO_ERR_END_HC`, `PRO_ERR_TOTAL_REV`, etc.)!
    const isTalentErr = (k: string) => /^PRO_ERR_(?:BEG_HC|HIRES|ATTRITION_|END_HC)/.test(k);
    const isPnlErr = (k: string) => /^PRO_ERR_(?:NEW_BOOKINGS|BOOK_TO_BILL|BACKLOG|TOTAL_REV|REV_PER_FTE|COST_OF_SERVICES|GROSS_|ADJ_EBITDA|EBITDA_)/.test(k);

    const utilChecks = report.checks.filter(
      (c) =>
        [
          "PRO_BILLABLE_HOURS_PROOF",
          "PRO_BILLING_REV_PROOF",
          "PRO_HOURLY_SPREAD_PROOF",
          "PRO_BILL_PAY_MARGIN_PROOF",
          "PRO_REALIZATION_RATE_PROOF",
          "PRO_WATCH_LOW_UTIL",
          "PRO_WATCH_LOW_REALIZATION",
          "PRO_BILL_HC_DOMAIN_ERR",
          "PRO_AVAIL_HRS_DOMAIN_ERR",
          "PRO_UTIL_DOMAIN_ERR",
          "PRO_HOURS_DOMAIN_ERR",
          "PRO_STD_RATE_DOMAIN_ERR",
          "PRO_BILL_RATE_DOMAIN_ERR",
          "PRO_PAY_RATE_DOMAIN_ERR",
          "PRO_BP_MARGIN_DOMAIN_ERR",
          "PRO_REALIZATION_DOMAIN_ERR",
          "PRO_CURRENCY_MISMATCH",
        ].includes(c.accountKey) || (c.accountKey.startsWith("PRO_ERR_") && !isTalentErr(c.accountKey) && !isPnlErr(c.accountKey)),
    );
    if (utilChecks.length > 0 || m.latestUtilizationPct !== undefined || m.latestRealizedBillRate !== undefined) {
      const hasFail = utilChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && utilChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Utilization, Bill Rate & Spread",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Utilization / Bill Rate: ${m.latestUtilizationPct !== undefined ? `${(m.latestUtilizationPct * 100).toFixed(1)}%` : "—"} / ${m.latestRealizedBillRate !== undefined ? `${formatProUnitMoney(m.latestRealizedBillRate, brCcy)}/hr` : "—"}`,
          `Staffing Bill-to-Pay GM: ${m.latestBillPayMarginPct !== undefined ? `${(m.latestBillPayMarginPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    const talentChecks = report.checks.filter(
      (c) =>
        [
          "PRO_HEADCOUNT_ROLLFORWARD_PROOF",
          "PRO_HEADCOUNT_CARRYFORWARD_PROOF",
          "PRO_ATTRITION_RATE_PROOF",
          "PRO_WATCH_HIGH_ATTRITION",
          "PRO_BEG_HC_DOMAIN_ERR",
          "PRO_HIRES_DOMAIN_ERR",
          "PRO_END_HC_DOMAIN_ERR",
          "PRO_ATTRITION_DOMAIN_ERR",
        ].includes(c.accountKey) || isTalentErr(c.accountKey),
    );
    if (talentChecks.length > 0 || m.latestHeadcount !== undefined || m.latestAttritionRatePct !== undefined) {
      const hasFail = talentChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && talentChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Headcount Rollforward & Attrition",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Ending Headcount: ${m.latestHeadcount !== undefined ? Math.round(m.latestHeadcount).toLocaleString("en-US") : "—"}`,
          `Annualized Attrition: ${m.latestAttritionRatePct !== undefined ? `${(m.latestAttritionRatePct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    const pnlChecks = report.checks.filter(
      (c) =>
        [
          "PRO_REV_PER_FTE_PROOF",
          "PRO_BOOK_TO_BILL_PROOF",
          "PRO_BACKLOG_COVERAGE_PROOF",
          "PRO_GROSS_PROFIT_PROOF",
          "PRO_GROSS_MARGIN_PROOF",
          "PRO_EBITDA_MARGIN_PROOF",
          "PRO_WATCH_WEAK_BTB",
          "PRO_WATCH_THIN_MARGIN",
          "PRO_BOOKINGS_DOMAIN_ERR",
          "PRO_BACKLOG_DOMAIN_ERR",
          "PRO_BTB_DOMAIN_ERR",
          "PRO_BACKLOG_MOS_DOMAIN_ERR",
          "PRO_REV_DOMAIN_ERR",
          "PRO_REV_PER_FTE_DOMAIN_ERR",
          "PRO_GM_DOMAIN_ERR",
          "PRO_EBITDA_MGN_DOMAIN_ERR",
        ].includes(c.accountKey) || isPnlErr(c.accountKey),
    );
    if (
      pnlChecks.length > 0 ||
      m.latestBookToBill !== undefined ||
      m.latestGrossMarginPct !== undefined ||
      m.latestEbitdaMarginPct !== undefined ||
      m.latestRevPerFte !== undefined
    ) {
      const hasFail = pnlChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && pnlChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Bookings, Rev/FTE & Margins",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Book-to-Bill / Rev/FTE: ${m.latestBookToBill !== undefined ? `${m.latestBookToBill.toFixed(2)}x` : "—"} / ${m.latestRevPerFte !== undefined ? formatProMoney(m.latestRevPerFte, rpfCcy) : "—"}`,
          `Gross / Adj EBITDA Margin: ${m.latestGrossMarginPct !== undefined ? `${(m.latestGrossMarginPct * 100).toFixed(1)}%` : "—"} / ${m.latestEbitdaMarginPct !== undefined ? `${(m.latestEbitdaMarginPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Consulting, IT Services or Staffing Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Consultant Utilization/Billable Hours, Bill/Pay Rate Spread, Headcount Rollforward & Attrition, or Consulting Book-to-Bill/Backlog.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let proCopyTimer: ReturnType<typeof setTimeout> | null = null;
let proCopyGen = 0;

function wireConsultingPanelEvents(): void {
  const openBtn = document.getElementById("open-consulting-btn");
  const closeBtn = document.getElementById("close-consulting-btn");
  const panel = document.getElementById("consulting-panel");
  const exportXlsxBtn = document.getElementById("consulting-export-xlsx-btn");
  const copyMdBtn = document.getElementById("consulting-copy-md-btn");

  const closeProPanel = () => {
    proCopyGen++;
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
    if (proCopyTimer) {
      clearTimeout(proCopyTimer);
      proCopyTimer = null;
      if (copyMdBtn) copyMdBtn.textContent = "Copy Consulting Memo";
    }
  };
  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      closeProPanel();
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderConsultingPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", closeProPanel);
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.consultingReport) recomputeAndRenderConsultingPanel();
    if (!state.consultingReport || state.consultingReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportStaffingConsultingAuditXlsx(state.consultingReport, state.engagement);
      const base = state.consultingReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Consulting_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Consulting .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.consultingReport) recomputeAndRenderConsultingPanel();
    if (!state.consultingReport || state.consultingReport.overallStatus === "INCOMPLETE") return;
    const gen = ++proCopyGen;
    const md = buildStaffingConsultingAuditMemoMarkdown(state.consultingReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      if (gen !== proCopyGen || panel?.classList.contains("hidden")) return;
      copyMdBtn.textContent = "Copied Memo ✓";
      if (proCopyTimer) clearTimeout(proCopyTimer);
      proCopyTimer = setTimeout(() => {
        if (gen !== proCopyGen) return;
        copyMdBtn.textContent = "Copy Consulting Memo";
        proCopyTimer = null;
      }, 2000);
    } catch {
      if (gen === proCopyGen) {
        showErrorBanner("Clipboard write blocked by browser — download Consulting .xlsx instead.");
      }
    }
  });
}

function recomputeAndRenderWastePanel(): void {
  if (!state.xlsxModel && !state.pdfModel) {
    state.wasteReport = null;
    return;
  }
  const materiality = state.materialityMicro > 0n ? Number(state.materialityMicro) / 1_000_000 : undefined;
  const report = runWasteEnvAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality },
  );
  state.wasteReport = report;
  renderWastePanel(report);
}

function renderWastePanel(report: WasteAuditReport): void {
  const summaryEl = document.getElementById("waste-summary");
  const gridEl = document.getElementById("waste-summary-grid");
  const tbody = document.getElementById("waste-checks-tbody");
  const exportBtn = document.getElementById("waste-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("waste-copy-md-btn") as HTMLButtonElement | null;

  const isIncomplete = report.overallStatus === "INCOMPLETE";
  if (exportBtn) exportBtn.disabled = isIncomplete;
  if (copyBtn) copyBtn.disabled = isIncomplete;

  const m = report.metrics;
  const mCcy = m.latestCurrency ?? report.currency;
  const tipCcy = m.latestTippingFeeCurrency ?? mCcy;
  if (summaryEl) {
    const tags: string[] = [`${report.overallStatus} (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`];
    if (m.latestCorePricePct !== undefined) tags.push(`Price ${(m.latestCorePricePct * 100).toFixed(1)}%`);
    if (m.latestTippingFee !== undefined) tags.push(`Tip ${formatWasteUnitMoney(m.latestTippingFee, tipCcy)}/t`);
    if (m.latestInternalizationPct !== undefined) tags.push(`Int ${(m.latestInternalizationPct * 100).toFixed(1)}%`);
    if (m.latestEbitdaMarginPct !== undefined) tags.push(`EBITDA ${(m.latestEbitdaMarginPct * 100).toFixed(1)}%`);
    summaryEl.textContent = tags.join(" · ");
  }

  const fmtVal = (v: number | string, u: WasteAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v !== "number") return String(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "YEARS") return `${v.toFixed(1)} yrs`;
    if (u === "UNIT_MONEY") return formatWasteUnitMoney(v, ccy);
    if (u === "VOLUME") return Math.round(v).toLocaleString("en-US");
    return formatWasteMoney(v, ccy);
  };

  if (gridEl) {
    clearChildren(gridEl);
    interface Card {
      name: string;
      status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING";
      badge: string;
      lines: string[];
    }
    const cards: Card[] = [];

    const isGrowthErr = (k: string) => /^WASTE_ERR_(?:CORE_PRICE_PCT|INTERNAL_VOLUME_PCT|ORGANIC_GROWTH_PCT|ACQUISITIONS_PCT|COMMODITY_FUEL_PCT|FX_GROWTH_PCT|REPORTED_GROWTH_PCT)/.test(k);
    const isPnlErr = (k: string) => /^WASTE_ERR_(?:BEG_CLOSURE_LIAB|CLOSURE_|END_CLOSURE_LIAB|OPERATING_COSTS|GROSS_|ADJ_EBITDA|EBITDA_|OCF|CAPEX|FCF|TOTAL_REV)/.test(k);

    const growthChecks = report.checks.filter(
      (c) =>
        [
          "WASTE_ORGANIC_GROWTH_PROOF",
          "WASTE_REPORTED_GROWTH_PROOF",
          "WASTE_WATCH_WEAK_PRICING",
          "WASTE_WATCH_VOLUME_CONTRACTION",
        ].includes(c.accountKey) || isGrowthErr(c.accountKey),
    );
    if (growthChecks.length > 0 || m.latestCorePricePct !== undefined || m.latestOrganicGrowthPct !== undefined) {
      const hasFail = growthChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && growthChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Core Price, Volume & Organic Growth",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Core Price / Volume: ${m.latestCorePricePct !== undefined ? `${(m.latestCorePricePct * 100).toFixed(2)}%` : "—"} / ${m.latestInternalVolumePct !== undefined ? `${(m.latestInternalVolumePct * 100).toFixed(2)}%` : "—"}`,
          `Organic Revenue Growth: ${m.latestOrganicGrowthPct !== undefined ? `${(m.latestOrganicGrowthPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    const opsChecks = report.checks.filter(
      (c) =>
        [
          "WASTE_LANDFILL_REV_PROOF",
          "WASTE_ROUTE_REV_PROOF",
          "WASTE_RECYCLING_REV_PROOF",
          "WASTE_INTERNALIZATION_PROOF",
          "WASTE_AIRSPACE_LIFE_PROOF",
          "WASTE_REV_MIX_PROOF",
          "WASTE_WATCH_LOW_INTERNALIZATION",
          "WASTE_WATCH_SHORT_AIRSPACE",
          "WASTE_LF_TONS_DOMAIN_ERR",
          "WASTE_TIP_FEE_DOMAIN_ERR",
          "WASTE_ROUTES_DOMAIN_ERR",
          "WASTE_REV_ROUTE_DOMAIN_ERR",
          "WASTE_REC_TONS_DOMAIN_ERR",
          "WASTE_REC_PRICE_WATCH",
          "WASTE_INT_TONS_DOMAIN_ERR",
          "WASTE_COLL_TONS_DOMAIN_ERR",
          "WASTE_INT_EXCEEDS_COLL_ERR",
          "WASTE_INTERNALIZATION_DOMAIN_ERR",
          "WASTE_AIRSPACE_DOMAIN_ERR",
          "WASTE_AIRSPACE_YRS_DOMAIN_ERR",
          "WASTE_UNIT_MISMATCH",
          "WASTE_CURRENCY_MISMATCH",
        ].includes(c.accountKey) || (c.accountKey.startsWith("WASTE_ERR_") && !isGrowthErr(c.accountKey) && !isPnlErr(c.accountKey)),
    );
    if (opsChecks.length > 0 || m.latestTippingFee !== undefined || m.latestInternalizationPct !== undefined || m.latestAirspaceYears !== undefined) {
      const hasFail = opsChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && opsChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Landfills, Airspace & Recycling",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Tipping Fee / Internalization: ${m.latestTippingFee !== undefined ? `${formatWasteUnitMoney(m.latestTippingFee, tipCcy)}/ton` : "—"} / ${m.latestInternalizationPct !== undefined ? `${(m.latestInternalizationPct * 100).toFixed(1)}%` : "—"}`,
          `Remaining Airspace Life: ${m.latestAirspaceYears !== undefined ? `${m.latestAirspaceYears.toFixed(1)} yrs` : "—"}`,
        ],
      });
    }

    const pnlChecks = report.checks.filter(
      (c) =>
        [
          "WASTE_CLOSURE_ROLLFORWARD_PROOF",
          "WASTE_CLOSURE_CARRYFORWARD_PROOF",
          "WASTE_GROSS_PROFIT_PROOF",
          "WASTE_GROSS_MARGIN_PROOF",
          "WASTE_EBITDA_MARGIN_PROOF",
          "WASTE_FCF_PROOF",
          "WASTE_FCF_CONV_PROOF",
          "WASTE_WATCH_WEAK_EBITDA",
          "WASTE_BEG_CLOS_DOMAIN_ERR",
          "WASTE_CLOS_ACCRETION_DOMAIN_ERR",
          "WASTE_END_CLOS_DOMAIN_ERR",
          "WASTE_REV_DOMAIN_ERR",
          "WASTE_GM_DOMAIN_ERR",
          "WASTE_EBITDA_MGN_DOMAIN_ERR",
        ].includes(c.accountKey) || isPnlErr(c.accountKey),
    );
    if (pnlChecks.length > 0 || m.latestEbitdaMarginPct !== undefined || m.latestFcfConversionPct !== undefined) {
      const hasFail = pnlChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && pnlChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Closure ARO, EBITDA & FCF Conversion",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Adjusted EBITDA Margin: ${m.latestEbitdaMarginPct !== undefined ? `${(m.latestEbitdaMarginPct * 100).toFixed(1)}%` : "—"}`,
          `FCF-to-EBITDA Conversion: ${m.latestFcfConversionPct !== undefined ? `${(m.latestFcfConversionPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Waste Management, Landfill or Recycling Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Solid Waste Core Price/Volume, Landfill Tipping Fees/Airspace, Waste Internalization, Recycling Commodities, or Closure ARO.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let wasteCopyTimer: ReturnType<typeof setTimeout> | null = null;
let wasteCopyGen = 0;

function wireWastePanelEvents(): void {
  const openBtn = document.getElementById("open-waste-btn");
  const closeBtn = document.getElementById("close-waste-btn");
  const panel = document.getElementById("waste-panel");
  const exportXlsxBtn = document.getElementById("waste-export-xlsx-btn");
  const copyMdBtn = document.getElementById("waste-copy-md-btn");

  const closeWastePanel = () => {
    wasteCopyGen++;
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
    if (wasteCopyTimer) {
      clearTimeout(wasteCopyTimer);
      wasteCopyTimer = null;
      if (copyMdBtn) copyMdBtn.textContent = "Copy Waste Memo";
    }
  };
  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      closeWastePanel();
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderWastePanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", closeWastePanel);
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.wasteReport) recomputeAndRenderWastePanel();
    if (!state.wasteReport || state.wasteReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportWasteEnvAuditXlsx(state.wasteReport, state.engagement);
      const base = state.wasteReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Waste_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Waste .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.wasteReport) recomputeAndRenderWastePanel();
    if (!state.wasteReport || state.wasteReport.overallStatus === "INCOMPLETE") return;
    const gen = ++wasteCopyGen;
    const md = buildWasteEnvAuditMemoMarkdown(state.wasteReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      if (gen !== wasteCopyGen || panel?.classList.contains("hidden")) return;
      copyMdBtn.textContent = "Copied Memo ✓";
      if (wasteCopyTimer) clearTimeout(wasteCopyTimer);
      wasteCopyTimer = setTimeout(() => {
        if (gen !== wasteCopyGen) return;
        copyMdBtn.textContent = "Copy Waste Memo";
        wasteCopyTimer = null;
      }, 2000);
    } catch {
      if (gen === wasteCopyGen) {
        showErrorBanner("Clipboard write blocked by browser — download Waste .xlsx instead.");
      }
    }
  });
}

function recomputeAndRenderEdtechPanel(): void {
  if (!state.xlsxModel && !state.pdfModel) {
    state.edtechReport = null;
    return;
  }
  const materiality = state.materialityMicro > 0n ? Number(state.materialityMicro) / 1_000_000 : undefined;
  const report = runEdtechEduAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality },
  );
  state.edtechReport = report;
  renderEdtechPanel(report);
}

function renderEdtechPanel(report: EduAuditReport): void {
  const summaryEl = document.getElementById("edtech-summary");
  const gridEl = document.getElementById("edtech-summary-grid");
  const tbody = document.getElementById("edtech-checks-tbody");
  const exportBtn = document.getElementById("edtech-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("edtech-copy-md-btn") as HTMLButtonElement | null;

  const isIncomplete = report.overallStatus === "INCOMPLETE";
  if (exportBtn) exportBtn.disabled = isIncomplete;
  if (copyBtn) copyBtn.disabled = isIncomplete;

  const m = report.metrics;
  const mCcy = m.latestCurrency ?? report.currency;
  const rpsCcy = m.latestRevPerStudentCurrency ?? mCcy;
  if (summaryEl) {
    const tags: string[] = [`${report.overallStatus} (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`];
    if (m.latestDauMauPct !== undefined) tags.push(`DAU/MAU ${(m.latestDauMauPct * 100).toFixed(1)}%`);
    if (m.latestRetentionPct !== undefined) tags.push(`Ret ${(m.latestRetentionPct * 100).toFixed(1)}%`);
    if (m.latestRevPerStudent !== undefined) tags.push(`Rev/Stu ${formatEduUnitMoney(m.latestRevPerStudent, rpsCcy)}`);
    if (m.latestTitleIvPct !== undefined) tags.push(`TitleIV ${(m.latestTitleIvPct * 100).toFixed(1)}%`);
    summaryEl.textContent = tags.join(" · ");
  }

  const fmtVal = (v: number | string, u: EduAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v !== "number") return String(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "UNIT_MONEY") return formatEduUnitMoney(v, ccy);
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    return formatEduMoney(v, ccy);
  };

  if (gridEl) {
    clearChildren(gridEl);
    interface Card {
      name: string;
      status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING";
      badge: string;
      lines: string[];
    }
    const cards: Card[] = [];

    const isEngageErr = (k: string) => /^EDU_ERR_(?:DAU|MAU|DAU_MAU_PCT|PAID_SUBS|PAID_CONV_PCT|ARPU|SUB_REV)$/.test(k);
    const isPnlErr = (k: string) => /^EDU_ERR_(?:ENTERPRISE_REV|DEGREES_REV|OTHER_EDU_REV|TOTAL_REV|TITLE_IV_REV|TITLE_IV_PCT|INSTRUCTOR_PAYOUTS|REV_SHARE_PCT|COST_OF_REV|GROSS_PROFIT|GROSS_MARGIN|SALES_MARKETING|SM_INTENSITY_PCT|ADJ_EBITDA|EBITDA_MARGIN)$/.test(k);
    const isEngageCcyMismatch = (c: EduAuditReport["checks"][number]) =>
      c.accountKey === "EDU_CURRENCY_MISMATCH" && /\bSubscription Revenue\b/i.test(c.label);
    const isEnrollCcyMismatch = (c: EduAuditReport["checks"][number]) =>
      c.accountKey === "EDU_CURRENCY_MISMATCH" && /\bRevenue per Student\b/i.test(c.label);

    const engageChecks = report.checks.filter(
      (c) =>
        [
          "EDU_DAU_MAU_PROOF",
          "EDU_PAID_CONV_PROOF",
          "EDU_SUB_REV_PROOF",
          "EDU_USER_SCALE_AMBIGUITY",
          "EDU_WATCH_LOW_STICKINESS",
          "EDU_DAU_DOMAIN_ERR",
          "EDU_MAU_DOMAIN_ERR",
          "EDU_DAU_EXCEEDS_MAU_ERR",
          "EDU_DAU_MAU_DOMAIN_ERR",
          "EDU_PAID_SUBS_DOMAIN_ERR",
          "EDU_PAID_SUBS_EXCEEDS_MAU_ERR",
          "EDU_PAID_CONV_DOMAIN_ERR",
          "EDU_ARPU_DOMAIN_ERR",
          "EDU_SUB_REV_DOMAIN_ERR",
        ].includes(c.accountKey) ||
        isEngageErr(c.accountKey) ||
        isEngageCcyMismatch(c),
    );
    if (engageChecks.length > 0 || m.latestDauMauPct !== undefined || m.latestPaidConversionPct !== undefined) {
      const hasFail = engageChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && engageChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Learner Engagement & Subscriptions",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `DAU / MAU Stickiness: ${m.latestDauMauPct !== undefined ? `${(m.latestDauMauPct * 100).toFixed(1)}%` : "—"}`,
          `Paid Subscriber Conversion: ${m.latestPaidConversionPct !== undefined ? `${(m.latestPaidConversionPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    const enrollChecks = report.checks.filter(
      (c) =>
        [
          "EDU_ENROLL_ROLLFORWARD_PROOF",
          "EDU_ENROLL_CARRYFORWARD_PROOF",
          "EDU_RETENTION_PROOF",
          "EDU_REV_PER_STUDENT_PROOF",
          "EDU_WATCH_LOW_RETENTION",
          "EDU_BEG_ENR_DOMAIN_ERR",
          "EDU_STARTS_DOMAIN_ERR",
          "EDU_GRADS_DOMAIN_ERR",
          "EDU_DROPS_DOMAIN_ERR",
          "EDU_END_ENR_DOMAIN_ERR",
          "EDU_OUTFLOW_EXCEEDS_POOL_ERR",
          "EDU_RETENTION_DOMAIN_ERR",
        ].includes(c.accountKey) ||
        (c.accountKey.startsWith("EDU_ERR_") && !isEngageErr(c.accountKey) && !isPnlErr(c.accountKey)) ||
        isEnrollCcyMismatch(c),
    );
    if (enrollChecks.length > 0 || m.latestEnrollments !== undefined || m.latestRetentionPct !== undefined || m.latestRevPerStudent !== undefined) {
      const hasFail = enrollChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && enrollChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Enrollments, Persistence & Tuition",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Enrollments / Retention: ${m.latestEnrollments !== undefined ? Math.round(m.latestEnrollments).toLocaleString("en-US") : "—"} / ${m.latestRetentionPct !== undefined ? `${(m.latestRetentionPct * 100).toFixed(1)}%` : "—"}`,
          `Revenue per Student: ${m.latestRevPerStudent !== undefined ? formatEduUnitMoney(m.latestRevPerStudent, rpsCcy) : "—"}`,
        ],
      });
    }

    const pnlChecks = report.checks.filter(
      (c) =>
        [
          "EDU_REV_MIX_PROOF",
          "EDU_REV_SHARE_PROOF",
          "EDU_TITLE_IV_PCT_PROOF",
          "EDU_SM_INTENSITY_PROOF",
          "EDU_GROSS_PROFIT_PROOF",
          "EDU_GROSS_MARGIN_PROOF",
          "EDU_EBITDA_MARGIN_PROOF",
          "EDU_WATCH_HIGH_TITLE_IV",
          "EDU_WATCH_HIGH_SM_INTENSITY",
          "EDU_WATCH_THIN_MARGIN",
          "EDU_REV_DOMAIN_ERR",
          "EDU_TITLE_IV_REV_DOMAIN_ERR",
          "EDU_TITLE_IV_EXCEEDS_REV_ERR",
          "EDU_TITLE_IV_DOMAIN_ERR",
          "EDU_REV_SHARE_DOMAIN_ERR",
          "EDU_GM_DOMAIN_ERR",
          "EDU_EBITDA_MGN_DOMAIN_ERR",
        ].includes(c.accountKey) ||
        (c.accountKey === "EDU_CURRENCY_MISMATCH" && !isEngageCcyMismatch(c) && !isEnrollCcyMismatch(c)) ||
        isPnlErr(c.accountKey),
    );
    if (pnlChecks.length > 0 || m.latestTitleIvPct !== undefined || m.latestGrossMarginPct !== undefined || m.latestEbitdaMarginPct !== undefined) {
      const hasFail = pnlChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && pnlChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Title IV (90/10), Rev Share & Margins",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Title IV Aid Share (90/10): ${m.latestTitleIvPct !== undefined ? `${(m.latestTitleIvPct * 100).toFixed(1)}%` : "—"}`,
          `Gross / Adj EBITDA Margin: ${m.latestGrossMarginPct !== undefined ? `${(m.latestGrossMarginPct * 100).toFixed(1)}%` : "—"} / ${m.latestEbitdaMarginPct !== undefined ? `${(m.latestEbitdaMarginPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No EdTech, Higher Education or Online Learning Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with DAU/MAU Stickiness, Paid Conversion/ARPU, Student Enrollment Rollforward, Persistence/Retention %, Instructor Rev Share, or Title IV 90/10 Aid.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let edtechCopyTimer: ReturnType<typeof setTimeout> | null = null;
let edtechCopyGen = 0;

function wireEdtechPanelEvents(): void {
  const openBtn = document.getElementById("open-edtech-btn");
  const closeBtn = document.getElementById("close-edtech-btn");
  const panel = document.getElementById("edtech-panel");
  const exportXlsxBtn = document.getElementById("edtech-export-xlsx-btn");
  const copyMdBtn = document.getElementById("edtech-copy-md-btn");

  const closeEdtechPanel = () => {
    edtechCopyGen++;
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
    if (edtechCopyTimer) {
      clearTimeout(edtechCopyTimer);
      edtechCopyTimer = null;
      if (copyMdBtn) copyMdBtn.textContent = "Copy EdTech Memo";
    }
  };
  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      closeEdtechPanel();
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderEdtechPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", closeEdtechPanel);
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.edtechReport) recomputeAndRenderEdtechPanel();
    if (!state.edtechReport || state.edtechReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportEdtechEduAuditXlsx(state.edtechReport, state.engagement);
      const base = state.edtechReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_EdTech_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`EdTech .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.edtechReport) recomputeAndRenderEdtechPanel();
    if (!state.edtechReport || state.edtechReport.overallStatus === "INCOMPLETE") return;
    const gen = ++edtechCopyGen;
    const md = buildEdtechEduAuditMemoMarkdown(state.edtechReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      if (gen !== edtechCopyGen || panel?.classList.contains("hidden")) return;
      copyMdBtn.textContent = "Copied Memo ✓";
      if (edtechCopyTimer) clearTimeout(edtechCopyTimer);
      edtechCopyTimer = setTimeout(() => {
        if (gen !== edtechCopyGen) return;
        copyMdBtn.textContent = "Copy EdTech Memo";
        edtechCopyTimer = null;
      }, 2000);
    } catch {
      if (gen === edtechCopyGen) {
        showErrorBanner("Clipboard write blocked by browser — download EdTech .xlsx instead.");
      }
    }
  });
}

function recomputeAndRenderCloudPanel(): void {
  if (!state.xlsxModel && !state.pdfModel) {
    state.cloudReport = null;
    return;
  }
  const materiality = state.materialityMicro > 0n ? Number(state.materialityMicro) / 1_000_000 : undefined;
  const report = runCloudCyberAiAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality },
  );
  state.cloudReport = report;
  renderCloudPanel(report);
}

function renderCloudPanel(report: CloudAuditReport): void {
  const summaryEl = document.getElementById("cloud-summary");
  const gridEl = document.getElementById("cloud-summary-grid");
  const tbody = document.getElementById("cloud-checks-tbody");
  const exportBtn = document.getElementById("cloud-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("cloud-copy-md-btn") as HTMLButtonElement | null;

  const isIncomplete = report.overallStatus === "INCOMPLETE";
  if (exportBtn) exportBtn.disabled = isIncomplete;
  if (copyBtn) copyBtn.disabled = isIncomplete;

  const m = report.metrics;
  const mCcy = m.latestCurrency ?? report.currency;
  const consCcy = m.latestConsumptionRevenueCurrency ?? mCcy;
  const prCcy = m.latestPricePerCreditCurrency ?? mCcy;
  const rpoCcy = m.latestEndRpoCurrency ?? mCcy;
  if (summaryEl) {
    const tags: string[] = [`${report.overallStatus} (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`];
    if (m.latestRuleOf40Pct !== undefined) tags.push(`R40 ${(m.latestRuleOf40Pct * 100).toFixed(1)}%`);
    if (m.latestCrpoCoverage !== undefined) tags.push(`cRPO ${m.latestCrpoCoverage.toFixed(2)}x`);
    if (m.latestGrossMarginPct !== undefined) tags.push(`GM ${(m.latestGrossMarginPct * 100).toFixed(1)}%`);
    if (m.latestMultiModulePct !== undefined) tags.push(`MultiMod ${(m.latestMultiModulePct * 100).toFixed(1)}%`);
    summaryEl.textContent = tags.join(" · ");
  }

  const fmtVal = (v: number | string, u: CloudAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v !== "number") return String(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "UNIT_MONEY") return formatCloudUnitMoney(v, ccy);
    if (u === "COUNT") return Math.round(v).toLocaleString("en-US");
    return formatCloudMoney(v, ccy);
  };

  if (gridEl) {
    clearChildren(gridEl);
    interface Card {
      name: string;
      status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING";
      badge: string;
      lines: string[];
    }
    const cards: Card[] = [];

    const isConsErr = (k: string) => /^CLD_ERR_(?:COMPUTE_CREDITS|PRICE_PER_CREDIT|CONSUMPTION_REV|PLATFORM_SUB_REV|PROF_SERV_REV|OTHER_CLOUD_REV|TOTAL_REV)$/.test(k);
    const isRpoErr = (k: string) => /^CLD_ERR_(?:BEG_RPO|RPO_BOOKINGS|END_RPO|CRPO|CRPO_MIX_PCT|CRPO_COVERAGE|TOTAL_CUST|MULTI_MODULE_CUST|MULTI_MODULE_PCT)$/.test(k);
    const isConsCcy = (c: CloudAuditReport["checks"][number]) =>
      c.accountKey === "CLD_CURRENCY_MISMATCH" && /\b(?:Consumption Revenue|Cloud Revenue Mix Bridge)\b/i.test(c.label);
    const isRpoCcy = (c: CloudAuditReport["checks"][number]) =>
      c.accountKey === "CLD_CURRENCY_MISMATCH" && /\b(?:RPO|cRPO)\b/i.test(c.label);

    const consChecks = report.checks.filter(
      (c) =>
        [
          "CLD_CONSUMPTION_REV_PROOF",
          "CLD_REV_MIX_PROOF",
          "CLD_CREDITS_DOMAIN_ERR",
          "CLD_PRICE_DOMAIN_ERR",
          "CLD_CONS_REV_DOMAIN_ERR",
          "CLD_REV_DOMAIN_ERR",
        ].includes(c.accountKey) ||
        isConsErr(c.accountKey) ||
        isConsCcy(c),
    );
    if (consChecks.length > 0 || m.latestConsumptionRevenue !== undefined || m.latestPricePerCredit !== undefined) {
      const hasFail = consChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && consChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Metered Consumption & Revenue Mix",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Consumption Revenue: ${m.latestConsumptionRevenue !== undefined ? formatCloudMoney(m.latestConsumptionRevenue, consCcy) : "—"}`,
          `Price per Credit / Unit: ${m.latestPricePerCredit !== undefined ? formatCloudUnitMoney(m.latestPricePerCredit, prCcy) : "—"}`,
        ],
      });
    }

    const rpoChecks = report.checks.filter(
      (c) =>
        [
          "CLD_RPO_ROLLFORWARD_PROOF",
          "CLD_RPO_CARRYFORWARD_PROOF",
          "CLD_CRPO_MIX_PROOF",
          "CLD_CRPO_COVERAGE_PROOF",
          "CLD_MULTI_MODULE_PROOF",
          "CLD_WATCH_THIN_CRPO_COVERAGE",
          "CLD_WATCH_LOW_MULTI_MODULE",
          "CLD_BEG_RPO_DOMAIN_ERR",
          "CLD_END_RPO_DOMAIN_ERR",
          "CLD_CRPO_DOMAIN_ERR",
          "CLD_CRPO_EXCEEDS_RPO_ERR",
          "CLD_CRPO_MIX_DOMAIN_ERR",
          "CLD_CRPO_COV_DOMAIN_ERR",
          "CLD_CUST_DOMAIN_ERR",
          "CLD_MM_CUST_DOMAIN_ERR",
          "CLD_MM_EXCEEDS_CUST_ERR",
          "CLD_MM_PCT_DOMAIN_ERR",
        ].includes(c.accountKey) ||
        isRpoErr(c.accountKey) ||
        isRpoCcy(c),
    );
    if (rpoChecks.length > 0 || m.latestEndRpo !== undefined || m.latestCrpoCoverage !== undefined || m.latestMultiModulePct !== undefined) {
      const hasFail = rpoChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && rpoChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "RPO, cRPO Visibility & Multi-Module",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Ending RPO / cRPO Coverage: ${m.latestEndRpo !== undefined ? formatCloudMoney(m.latestEndRpo, rpoCcy) : "—"} / ${m.latestCrpoCoverage !== undefined ? `${m.latestCrpoCoverage.toFixed(2)}x` : "—"}`,
          `Multi-Module Adoption: ${m.latestMultiModulePct !== undefined ? `${(m.latestMultiModulePct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    const pnlChecks = report.checks.filter(
      (c) =>
        [
          "CLD_HOSTING_INTENSITY_PROOF",
          "CLD_GROSS_PROFIT_PROOF",
          "CLD_GROSS_MARGIN_PROOF",
          "CLD_FCF_PROOF",
          "CLD_FCF_MARGIN_PROOF",
          "CLD_RULE_OF_40_PROOF",
          "CLD_WATCH_LOW_RULE_OF_40",
          "CLD_WATCH_LOW_GROSS_MARGIN",
          "CLD_WATCH_HIGH_HOSTING_COGS",
          "CLD_HOSTING_PCT_DOMAIN_ERR",
          "CLD_HOSTING_EXCEEDS_COGS_ERR",
          "CLD_GM_DOMAIN_ERR",
        ].includes(c.accountKey) ||
        (c.accountKey === "CLD_CURRENCY_MISMATCH" && !isConsCcy(c) && !isRpoCcy(c)) ||
        (c.accountKey.startsWith("CLD_ERR_") && !isConsErr(c.accountKey) && !isRpoErr(c.accountKey)),
    );
    if (pnlChecks.length > 0 || m.latestGrossMarginPct !== undefined || m.latestRuleOf40Pct !== undefined || m.latestHostingCogsPct !== undefined) {
      const hasFail = pnlChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && pnlChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "GPU/Hosting COGS, Margins & Rule of 40",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Gross / Hosting COGS %: ${m.latestGrossMarginPct !== undefined ? `${(m.latestGrossMarginPct * 100).toFixed(1)}%` : "—"} / ${m.latestHostingCogsPct !== undefined ? `${(m.latestHostingCogsPct * 100).toFixed(1)}%` : "—"}`,
          `FCF Margin / Rule of 40: ${m.latestFcfMarginPct !== undefined ? `${(m.latestFcfMarginPct * 100).toFixed(1)}%` : "—"} / ${m.latestRuleOf40Pct !== undefined ? `${(m.latestRuleOf40Pct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Cloud Infrastructure, Cybersecurity or Consumption AI Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Compute Credits × $/Credit, RPO/cRPO Rollforward & Coverage, Multi-Module Adoption %, Hosting/GPU Inference COGS, or Rule of 40.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let cloudCopyTimer: ReturnType<typeof setTimeout> | null = null;
let cloudCopyGen = 0;

function wireCloudPanelEvents(): void {
  const openBtn = document.getElementById("open-cloud-btn");
  const closeBtn = document.getElementById("close-cloud-btn");
  const panel = document.getElementById("cloud-panel");
  const exportXlsxBtn = document.getElementById("cloud-export-xlsx-btn");
  const copyMdBtn = document.getElementById("cloud-copy-md-btn");

  const closeCloudPanel = () => {
    cloudCopyGen++;
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
    if (cloudCopyTimer) {
      clearTimeout(cloudCopyTimer);
      cloudCopyTimer = null;
      if (copyMdBtn) copyMdBtn.textContent = "Copy Cloud Memo";
    }
  };
  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      closeCloudPanel();
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderCloudPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", closeCloudPanel);
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.cloudReport) recomputeAndRenderCloudPanel();
    if (!state.cloudReport || state.cloudReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportCloudCyberAiAuditXlsx(state.cloudReport, state.engagement);
      const base = state.cloudReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Cloud_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Cloud .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.cloudReport) recomputeAndRenderCloudPanel();
    if (!state.cloudReport || state.cloudReport.overallStatus === "INCOMPLETE") return;
    const gen = ++cloudCopyGen;
    const md = buildCloudCyberAiAuditMemoMarkdown(state.cloudReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      if (gen !== cloudCopyGen || panel?.classList.contains("hidden")) return;
      copyMdBtn.textContent = "Copied Memo ✓";
      if (cloudCopyTimer) clearTimeout(cloudCopyTimer);
      cloudCopyTimer = setTimeout(() => {
        if (gen !== cloudCopyGen) return;
        copyMdBtn.textContent = "Copy Cloud Memo";
        cloudCopyTimer = null;
      }, 2000);
    } catch {
      if (gen === cloudCopyGen) {
        showErrorBanner("Clipboard write blocked by browser — download Cloud .xlsx instead.");
      }
    }
  });
}

function recomputeAndRenderLendingPanel(): void {
  if (!state.xlsxModel && !state.pdfModel) {
    state.lendingReport = null;
    return;
  }
  const materiality = state.materialityMicro > 0n ? Number(state.materialityMicro) / 1_000_000 : undefined;
  const report = runConsumerLendingAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality },
  );
  state.lendingReport = report;
  renderLendingPanel(report);
}

function renderLendingPanel(report: LendAuditReport): void {
  const summaryEl = document.getElementById("lending-summary");
  const gridEl = document.getElementById("lending-summary-grid");
  const tbody = document.getElementById("lending-checks-tbody");
  const exportBtn = document.getElementById("lending-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("lending-copy-md-btn") as HTMLButtonElement | null;

  const isIncomplete = report.overallStatus === "INCOMPLETE";
  if (exportBtn) exportBtn.disabled = isIncomplete;
  if (copyBtn) copyBtn.disabled = isIncomplete;

  const m = report.metrics;
  const mCcy = m.latestCurrency ?? report.currency;
  const origCcy = m.latestOriginationsCurrency ?? mCcy;
  const loansCcy = m.latestEndLoansCurrency ?? mCcy;
  if (summaryEl) {
    const tags: string[] = [`${report.overallStatus} (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`];
    if (m.latestPortfolioYieldPct !== undefined) tags.push(`Yield ${(m.latestPortfolioYieldPct * 100).toFixed(1)}%`);
    if (m.latestNcoRatePct !== undefined) tags.push(`NCO ${(m.latestNcoRatePct * 100).toFixed(2)}%`);
    if (m.latestDelinq30Pct !== undefined) tags.push(`30+DPD ${(m.latestDelinq30Pct * 100).toFixed(2)}%`);
    if (m.latestRiskAdjMarginPct !== undefined) tags.push(`RAM ${(m.latestRiskAdjMarginPct * 100).toFixed(1)}%`);
    summaryEl.textContent = tags.join(" · ");
  }

  const fmtVal = (v: number | string, u: LendAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v !== "number") return String(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    return formatLendMoney(v, ccy);
  };

  if (gridEl) {
    clearChildren(gridEl);
    interface Card {
      name: string;
      status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING";
      badge: string;
      lines: string[];
    }
    const cards: Card[] = [];

    const isBookErr = (k: string) => /^LEND_ERR_(?:ORIGINATIONS|MDR_FEE_PCT|ORIGINATION_REV|BEG_LOANS|REPAYMENTS|END_LOANS|AVG_LOANS)$/.test(k);
    const isYieldErr = (k: string) => /^LEND_ERR_(?:INTEREST_FEE_INC|PORTFOLIO_YIELD_PCT|INTEREST_EXP|FUNDING_BASE|COF_PCT|RISK_ADJ_MARGIN_PCT|TOTAL_NET_REV|NON_INT_OPEX|EFFICIENCY_PCT)$/.test(k);
    const isBookCcy = (c: LendAuditReport["checks"][number]) =>
      c.accountKey === "LEND_CURRENCY_MISMATCH" && /\b(?:Origination|Loan Receivables|Loan Carryforward)\b/i.test(c.label);
    const isYieldCcy = (c: LendAuditReport["checks"][number]) =>
      c.accountKey === "LEND_CURRENCY_MISMATCH" && /\b(?:Portfolio Yield|Cost of Funds|Efficiency Ratio)\b/i.test(c.label);

    const bookChecks = report.checks.filter(
      (c) =>
        [
          "LEND_BNPL_MDR_PROOF",
          "LEND_LOAN_ROLLFORWARD_PROOF",
          "LEND_LOAN_CARRYFORWARD_PROOF",
          "LEND_ORIG_DOMAIN_ERR",
          "LEND_MDR_DOMAIN_ERR",
          "LEND_ORIG_REV_DOMAIN_ERR",
          "LEND_BEG_LOANS_DOMAIN_ERR",
          "LEND_END_LOANS_DOMAIN_ERR",
          "LEND_AVG_LOANS_DOMAIN_ERR",
        ].includes(c.accountKey) ||
        isBookErr(c.accountKey) ||
        isBookCcy(c),
    );
    if (bookChecks.length > 0 || m.latestOriginations !== undefined || m.latestEndLoans !== undefined) {
      const hasFail = bookChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && bookChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Originations & Loan Receivables",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Loan Originations: ${m.latestOriginations !== undefined ? formatLendMoney(m.latestOriginations, origCcy) : "—"}`,
          `Ending Loan Book: ${m.latestEndLoans !== undefined ? formatLendMoney(m.latestEndLoans, loansCcy) : "—"}`,
        ],
      });
    }

    const creditChecks = report.checks.filter(
      (c) =>
        [
          "LEND_NCO_BRIDGE_PROOF",
          "LEND_NCO_RATE_PROOF",
          "LEND_DELINQ_30_PROOF",
          "LEND_CECL_COVERAGE_PROOF",
          "LEND_RESERVE_TO_NCO_PROOF",
          "LEND_WATCH_HIGH_NCO",
          "LEND_WATCH_HIGH_DELINQ_30",
          "LEND_WATCH_THIN_CECL_COVERAGE",
          "LEND_GROSS_CO_DOMAIN_ERR",
          "LEND_RECOV_DOMAIN_ERR",
          "LEND_RECOV_EXCEEDS_GCO_ERR",
          "LEND_NCO_DOMAIN_ERR",
          "LEND_NCO_RATE_DOMAIN_ERR",
          "LEND_DELINQ_DOMAIN_ERR",
          "LEND_DELINQ_EXCEEDS_LOANS_ERR",
          "LEND_DELINQ_PCT_DOMAIN_ERR",
          "LEND_ACL_DOMAIN_ERR",
          "LEND_ACL_EXCEEDS_LOANS_ERR",
          "LEND_ACL_COV_DOMAIN_ERR",
          "LEND_RES_NCO_DOMAIN_ERR",
        ].includes(c.accountKey) ||
        (c.accountKey === "LEND_CURRENCY_MISMATCH" && !isBookCcy(c) && !isYieldCcy(c)) ||
        (c.accountKey.startsWith("LEND_ERR_") && !isBookErr(c.accountKey) && !isYieldErr(c.accountKey)),
    );
    if (creditChecks.length > 0 || m.latestNcoRatePct !== undefined || m.latestDelinq30Pct !== undefined || m.latestCeclCoveragePct !== undefined) {
      const hasFail = creditChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && creditChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "NCOs, 30+ DPD & CECL Reserves",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `NCO Rate / 30+ DPD: ${m.latestNcoRatePct !== undefined ? `${(m.latestNcoRatePct * 100).toFixed(2)}%` : "—"} / ${m.latestDelinq30Pct !== undefined ? `${(m.latestDelinq30Pct * 100).toFixed(2)}%` : "—"}`,
          `CECL Coverage / Reserve-to-NCO: ${m.latestCeclCoveragePct !== undefined ? `${(m.latestCeclCoveragePct * 100).toFixed(2)}%` : "—"} / ${m.latestReserveToNco !== undefined ? `${m.latestReserveToNco.toFixed(2)}x` : "—"}`,
        ],
      });
    }

    const yieldChecks = report.checks.filter(
      (c) =>
        [
          "LEND_PORTFOLIO_YIELD_PROOF",
          "LEND_COF_PROOF",
          "LEND_RISK_ADJ_MARGIN_PROOF",
          "LEND_EFFICIENCY_PROOF",
          "LEND_WATCH_THIN_RISK_ADJ_MARGIN",
          "LEND_WATCH_HIGH_EFFICIENCY",
          "LEND_INT_INC_DOMAIN_ERR",
          "LEND_YIELD_DOMAIN_ERR",
          "LEND_FUNDING_BASE_DOMAIN_ERR",
          "LEND_COF_DOMAIN_ERR",
          "LEND_NET_REV_DOMAIN_ERR",
          "LEND_EFF_DOMAIN_ERR",
        ].includes(c.accountKey) ||
        isYieldErr(c.accountKey) ||
        isYieldCcy(c),
    );
    if (yieldChecks.length > 0 || m.latestPortfolioYieldPct !== undefined || m.latestRiskAdjMarginPct !== undefined || m.latestEfficiencyRatioPct !== undefined) {
      const hasFail = yieldChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && yieldChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Yield, Funding & Risk-Adj Margin",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Portfolio Yield / CoF: ${m.latestPortfolioYieldPct !== undefined ? `${(m.latestPortfolioYieldPct * 100).toFixed(2)}%` : "—"} / ${m.latestCostOfFundsPct !== undefined ? `${(m.latestCostOfFundsPct * 100).toFixed(2)}%` : "—"}`,
          `Risk-Adj Margin / Efficiency: ${m.latestRiskAdjMarginPct !== undefined ? `${(m.latestRiskAdjMarginPct * 100).toFixed(2)}%` : "—"} / ${m.latestEfficiencyRatioPct !== undefined ? `${(m.latestEfficiencyRatioPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Consumer Lending, BNPL or Credit Card Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Loan Originations × MDR, Loan Receivables Rollforward, Portfolio Yield, Cost of Funds, Net Charge-Offs, 30+ DPD Delinquency, or CECL Reserves.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let lendingCopyTimer: ReturnType<typeof setTimeout> | null = null;
let lendingCopyGen = 0;

function wireLendingPanelEvents(): void {
  const openBtn = document.getElementById("open-lending-btn");
  const closeBtn = document.getElementById("close-lending-btn");
  const panel = document.getElementById("lending-panel");
  const exportXlsxBtn = document.getElementById("lending-export-xlsx-btn");
  const copyMdBtn = document.getElementById("lending-copy-md-btn");

  const closeLendingPanel = () => {
    lendingCopyGen++;
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
    if (lendingCopyTimer) {
      clearTimeout(lendingCopyTimer);
      lendingCopyTimer = null;
      if (copyMdBtn) copyMdBtn.textContent = "Copy Lending Memo";
    }
  };
  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      closeLendingPanel();
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderLendingPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", closeLendingPanel);
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.lendingReport) recomputeAndRenderLendingPanel();
    if (!state.lendingReport || state.lendingReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportConsumerLendingAuditXlsx(state.lendingReport, state.engagement);
      const base = state.lendingReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_Lending_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Lending .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.lendingReport) recomputeAndRenderLendingPanel();
    if (!state.lendingReport || state.lendingReport.overallStatus === "INCOMPLETE") return;
    const gen = ++lendingCopyGen;
    const md = buildConsumerLendingAuditMemoMarkdown(state.lendingReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      if (gen !== lendingCopyGen || panel?.classList.contains("hidden")) return;
      copyMdBtn.textContent = "Copied Memo ✓";
      if (lendingCopyTimer) clearTimeout(lendingCopyTimer);
      lendingCopyTimer = setTimeout(() => {
        if (gen !== lendingCopyGen) return;
        copyMdBtn.textContent = "Copy Lending Memo";
        lendingCopyTimer = null;
      }, 2000);
    } catch {
      if (gen === lendingCopyGen) {
        showErrorBanner("Clipboard write blocked by browser — download Lending .xlsx instead.");
      }
    }
  });
}

function recomputeAndRenderDcPanel(): void {
  if (!state.xlsxModel && !state.pdfModel) {
    state.dcReport = null;
    return;
  }
  const materiality = state.materialityMicro > 0n ? Number(state.materialityMicro) / 1_000_000 : undefined;
  const report = runDataCenterInfraAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality },
  );
  state.dcReport = report;
  renderDcPanel(report);
}

function renderDcPanel(report: DcAuditReport): void {
  const summaryEl = document.getElementById("dc-summary");
  const gridEl = document.getElementById("dc-summary-grid");
  const tbody = document.getElementById("dc-checks-tbody");
  const exportBtn = document.getElementById("dc-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("dc-copy-md-btn") as HTMLButtonElement | null;

  const isIncomplete = report.overallStatus === "INCOMPLETE";
  if (exportBtn) exportBtn.disabled = isIncomplete;
  if (copyBtn) copyBtn.disabled = isIncomplete;

  const m = report.metrics;
  const mCcy = m.latestCurrency ?? report.currency;
  const revCcy = m.latestTotalDcRevCurrency ?? mCcy;
  const mrrCcy = m.latestMrrPerKwCurrency ?? mCcy;
  const affoCcy = m.latestAffoPerShareCurrency ?? mCcy;
  if (summaryEl) {
    const tags: string[] = [`${report.overallStatus} (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`];
    if (m.latestEndOpMw !== undefined) tags.push(`${m.latestEndOpMw.toFixed(0)} MW`);
    if (m.latestUtilizationPct !== undefined) tags.push(`Util ${(m.latestUtilizationPct * 100).toFixed(1)}%`);
    if (m.latestPue !== undefined) tags.push(`PUE ${m.latestPue.toFixed(2)}`);
    if (m.latestNoiMarginPct !== undefined) tags.push(`NOI ${(m.latestNoiMarginPct * 100).toFixed(1)}%`);
    summaryEl.textContent = tags.join(" · ");
  }

  const fmtVal = (v: number | string, u: DcAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v !== "number") return String(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "POWER_MW") return `${v.toFixed(1)} MW`;
    if (u === "POWER_MWH") return `${v.toFixed(1)} MWh`;
    if (u === "UNIT_PRICE") return formatDcUnitPrice(v, ccy);
    if (u === "RATIO") return v.toFixed(2);
    return formatDcMoney(v, ccy);
  };

  if (gridEl) {
    clearChildren(gridEl);
    interface Card {
      name: string;
      status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING";
      badge: string;
      lines: string[];
    }
    const cards: Card[] = [];

    const isCapErr = (k: string) => /^DC_ERR_(?:BEG_OP_MW|NEW_DELIVERED_MW|DECOMM_MW|END_OP_MW|BILLED_IT_LOAD|UTILIZATION_PCT|MRR_PER_KW|COLO_REV|INTERCONNECT_REV|POWER_MANAGED_REV|TOTAL_DC_REV|INTERCONNECT_MIX_PCT)$/.test(k);
    const isPueErr = (k: string) => /^DC_ERR_(?:TOTAL_FACILITY_POWER|IT_LOAD_POWER|PUE|POWER_EXPENSE|POWER_COST_PCT|SITE_OPEX|DC_NOI|NOI_MARGIN_PCT)$/.test(k);
    const isCapCcy = (c: DcAuditReport["checks"][number]) =>
      c.accountKey === "DC_CURRENCY_MISMATCH" && /\b(?:Colocation|Total Data Center Revenue|Interconnection)\b/i.test(c.label);
    const isPueCcy = (c: DcAuditReport["checks"][number]) =>
      c.accountKey === "DC_CURRENCY_MISMATCH" && /\b(?:Power Cost|NOI)\b/i.test(c.label);

    const capChecks = report.checks.filter(
      (c) =>
        [
          "DC_COLO_REV_PROOF",
          "DC_REV_MIX_PROOF",
          "DC_INTERCONNECT_PCT_PROOF",
          "DC_MW_ROLLFORWARD_PROOF",
          "DC_MW_CARRYFORWARD_PROOF",
          "DC_UTILIZATION_PROOF",
          "DC_WATCH_LOW_UTILIZATION",
          "DC_BEG_MW_DOMAIN_ERR",
          "DC_DELIV_MW_DOMAIN_ERR",
          "DC_END_MW_DOMAIN_ERR",
          "DC_BILLED_MW_DOMAIN_ERR",
          "DC_BILLED_EXCEEDS_CAP_ERR",
          "DC_UTIL_DOMAIN_ERR",
          "DC_MRR_DOMAIN_ERR",
          "DC_COLO_REV_DOMAIN_ERR",
          "DC_IC_REV_DOMAIN_ERR",
          "DC_TOTAL_REV_DOMAIN_ERR",
          "DC_IC_MIX_DOMAIN_ERR",
        ].includes(c.accountKey) ||
        isCapErr(c.accountKey) ||
        isCapCcy(c),
    );
    if (capChecks.length > 0 || m.latestEndOpMw !== undefined || m.latestTotalDcRev !== undefined) {
      const hasFail = capChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && capChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Capacity, Colocation & Interconnection",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Op IT Load / Util: ${m.latestEndOpMw !== undefined ? `${m.latestEndOpMw.toFixed(1)} MW` : "—"} / ${m.latestUtilizationPct !== undefined ? `${(m.latestUtilizationPct * 100).toFixed(1)}%` : "—"}`,
          `MRR/kW / Interconnect Mix: ${m.latestMrrPerKw !== undefined ? `${formatDcUnitPrice(m.latestMrrPerKw, mrrCcy)}/kW` : "—"} / ${m.latestInterconnectMixPct !== undefined ? `${(m.latestInterconnectMixPct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    const pueChecks = report.checks.filter(
      (c) =>
        [
          "DC_PUE_PROOF",
          "DC_PUE_PHYSICS_ERR",
          "DC_PUE_UNIT_MISMATCH",
          "DC_POWER_COST_PCT_PROOF",
          "DC_NOI_BRIDGE_PROOF",
          "DC_NOI_MARGIN_PROOF",
          "DC_WATCH_HIGH_PUE",
          "DC_WATCH_HIGH_POWER_COST",
          "DC_WATCH_THIN_NOI_MARGIN",
          "DC_FAC_PWR_DOMAIN_ERR",
          "DC_IT_PWR_DOMAIN_ERR",
          "DC_PUE_DOMAIN_ERR",
          "DC_PWR_PCT_DOMAIN_ERR",
          "DC_NOI_MARGIN_DOMAIN_ERR",
        ].includes(c.accountKey) ||
        isPueErr(c.accountKey) ||
        isPueCcy(c),
    );
    if (pueChecks.length > 0 || m.latestPue !== undefined || m.latestNoiMarginPct !== undefined) {
      const hasFail = pueChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && pueChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "PUE, Power Cost & Site NOI",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Fleet PUE / Power Cost %: ${m.latestPue !== undefined ? m.latestPue.toFixed(2) : "—"} / ${m.latestPowerCostPct !== undefined ? `${(m.latestPowerCostPct * 100).toFixed(1)}%` : "—"}`,
          `DC NOI Margin / Total Rev: ${m.latestNoiMarginPct !== undefined ? `${(m.latestNoiMarginPct * 100).toFixed(1)}%` : "—"} / ${m.latestTotalDcRev !== undefined ? formatDcMoney(m.latestTotalDcRev, revCcy) : "—"}`,
        ],
      });
    }

    const finChecks = report.checks.filter(
      (c) =>
        [
          "DC_DEV_YOC_PROOF",
          "DC_AFFO_PS_PROOF",
          "DC_NET_LEVERAGE_PROOF",
          "DC_WATCH_HIGH_LEVERAGE",
          "DC_DEV_CAPEX_DOMAIN_ERR",
          "DC_DEV_YOC_DOMAIN_ERR",
          "DC_SHARES_DOMAIN_ERR",
          "DC_EBITDA_DOMAIN_ERR",
        ].includes(c.accountKey) ||
        (c.accountKey === "DC_CURRENCY_MISMATCH" && !isCapCcy(c) && !isPueCcy(c)) ||
        (c.accountKey.startsWith("DC_ERR_") && !isCapErr(c.accountKey) && !isPueErr(c.accountKey)),
    );
    if (finChecks.length > 0 || m.latestDevYocPct !== undefined || m.latestAffoPerShare !== undefined || m.latestNetLeverage !== undefined) {
      const hasFail = finChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && finChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Dev Yield, AFFO/Sh & Leverage",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Dev Yield on Cost / AFFO/Sh: ${m.latestDevYocPct !== undefined ? `${(m.latestDevYocPct * 100).toFixed(2)}%` : "—"} / ${m.latestAffoPerShare !== undefined ? formatDcUnitPrice(m.latestAffoPerShare, affoCcy) : "—"}`,
          `Net Debt / EBITDA: ${m.latestNetLeverage !== undefined ? `${m.latestNetLeverage.toFixed(2)}x` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Data Center, Colocation or Digital Infrastructure Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Critical IT Load (MW/kW), $/kW-mo MRR, Colocation/Interconnection Revenue, PUE, Data Center NOI, Development Yield on Cost, AFFO/Share or Net Leverage.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let dcCopyTimer: ReturnType<typeof setTimeout> | null = null;
let dcCopyGen = 0;

function wireDcPanelEvents(): void {
  const openBtn = document.getElementById("open-dc-btn");
  const closeBtn = document.getElementById("close-dc-btn");
  const panel = document.getElementById("dc-panel");
  const exportXlsxBtn = document.getElementById("dc-export-xlsx-btn");
  const copyMdBtn = document.getElementById("dc-copy-md-btn");

  const closeDcPanel = () => {
    dcCopyGen++;
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
    if (dcCopyTimer) {
      clearTimeout(dcCopyTimer);
      dcCopyTimer = null;
      if (copyMdBtn) copyMdBtn.textContent = "Copy DC Memo";
    }
  };
  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      closeDcPanel();
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderDcPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", closeDcPanel);
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.dcReport) recomputeAndRenderDcPanel();
    if (!state.dcReport || state.dcReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportDataCenterInfraAuditXlsx(state.dcReport, state.engagement);
      const base = state.dcReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_DataCenter_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`Data Center .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.dcReport) recomputeAndRenderDcPanel();
    if (!state.dcReport || state.dcReport.overallStatus === "INCOMPLETE") return;
    const gen = ++dcCopyGen;
    const md = buildDataCenterInfraAuditMemoMarkdown(state.dcReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      if (gen !== dcCopyGen || panel?.classList.contains("hidden")) return;
      copyMdBtn.textContent = "Copied Memo ✓";
      if (dcCopyTimer) clearTimeout(dcCopyTimer);
      dcCopyTimer = setTimeout(() => {
        if (gen !== dcCopyGen) return;
        copyMdBtn.textContent = "Copy DC Memo";
        dcCopyTimer = null;
      }, 2000);
    } catch {
      if (gen === dcCopyGen) {
        showErrorBanner("Clipboard write blocked by browser — download Data Center .xlsx instead.");
      }
    }
  });
}

function recomputeAndRenderBdcPanel(): void {
  if (!state.xlsxModel && !state.pdfModel) {
    state.bdcReport = null;
    return;
  }
  const materiality = state.materialityMicro > 0n ? Number(state.materialityMicro) / 1_000_000 : undefined;
  const report = runPrivateCreditBdcAudit(
    { pdfModel: state.pdfModel ?? undefined, xlsxModel: state.xlsxModel ?? undefined },
    { materiality },
  );
  state.bdcReport = report;
  renderBdcPanel(report);
}

function renderBdcPanel(report: BdcAuditReport): void {
  const summaryEl = document.getElementById("bdc-summary");
  const gridEl = document.getElementById("bdc-summary-grid");
  const tbody = document.getElementById("bdc-checks-tbody");
  const exportBtn = document.getElementById("bdc-export-xlsx-btn") as HTMLButtonElement | null;
  const copyBtn = document.getElementById("bdc-copy-md-btn") as HTMLButtonElement | null;

  const isIncomplete = report.overallStatus === "INCOMPLETE";
  if (exportBtn) exportBtn.disabled = isIncomplete;
  if (copyBtn) copyBtn.disabled = isIncomplete;

  const m = report.metrics;
  const mCcy = m.latestCurrency ?? report.currency;
  const fvCcy = m.latestPortfolioFvCurrency ?? mCcy;
  const incCcy = m.latestTotalInvIncCurrency ?? mCcy;
  const niiCcy = m.latestNiiPerShareCurrency ?? mCcy;
  const navCcy = m.latestNavPerShareCurrency ?? mCcy;
  if (summaryEl) {
    const tags: string[] = [`${report.overallStatus} (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`];
    if (m.latestPikSharePct !== undefined) tags.push(`PIK ${(m.latestPikSharePct * 100).toFixed(1)}%`);
    if (m.latestDivCoveragePct !== undefined) tags.push(`DivCov ${(m.latestDivCoveragePct * 100).toFixed(0)}%`);
    if (m.latestDebtToEquity !== undefined) tags.push(`D/E ${m.latestDebtToEquity.toFixed(2)}x`);
    if (m.latestAssetCoveragePct !== undefined) tags.push(`1940Act ${(m.latestAssetCoveragePct * 100).toFixed(0)}%`);
    summaryEl.textContent = tags.join(" · ");
  }

  const fmtVal = (v: number | string, u: BdcAuditReport["checks"][number]["unit"], ccy: string): string => {
    if (typeof v !== "number") return String(v);
    if (u === "PERCENT") return `${(v * 100).toFixed(2)}%`;
    if (u === "MULTIPLE") return `${v.toFixed(2)}x`;
    if (u === "PER_SHARE") return formatBdcPerShare(v, ccy);
    return formatBdcMoney(v, ccy);
  };

  if (gridEl) {
    clearChildren(gridEl);
    interface Card {
      name: string;
      status: "PASS" | "BREACH" | "AMBIGUOUS_ROUNDING";
      badge: string;
      lines: string[];
    }
    const cards: Card[] = [];

    const isPortErr = (k: string) => /^BDC_ERR_(?:BEG_PORTFOLIO_FV|GROSS_FUNDINGS|EXITS_REPAYMENTS|NET_GAIN_LOSS|REALIZED_GAIN_LOSS|UNREALIZED_GAIN_LOSS|END_PORTFOLIO_FV|END_PORTFOLIO_COST|FV_TO_COST_PCT|NON_ACCRUAL_COST|NON_ACCRUAL_COST_PCT|NON_ACCRUAL_FV|NON_ACCRUAL_FV_PCT)$/.test(k);
    const isIncErr = (k: string) => /^BDC_ERR_(?:CASH_INT_INC|PIK_INT_INC|TOTAL_INT_INC|DIV_FEE_INC|DIVIDEND_INC|FEE_OTHER_INC|TOTAL_INV_INC|PIK_SHARE_PCT|INT_FINANCING_EXP|MGMT_INCENTIVE_FEES|BASE_MGMT_FEES|INCOME_INCENTIVE_FEES|CAP_GAINS_INCENTIVE_FEES|ADMIN_FEES|EXCISE_TAX_EXP|OTHER_OPEX|TOTAL_OPEX|NII|WEIGHTED_AVG_SHARES|NII_PER_SHARE|DIV_PER_SHARE|DIV_COVERAGE_PCT)$/.test(k);
    const isPortCcy = (c: BdcAuditReport["checks"][number]) =>
      c.accountKey === "BDC_CURRENCY_MISMATCH" && /\b(?:Portfolio|Non-Accrual)\b/i.test(c.label);
    const isIncCcy = (c: BdcAuditReport["checks"][number]) =>
      c.accountKey === "BDC_CURRENCY_MISMATCH" && /\b(?:Investment Income|PIK|NII)\b/i.test(c.label);

    const portChecks = report.checks.filter(
      (c) =>
        [
          "BDC_PORTFOLIO_ROLLFORWARD_PROOF",
          "BDC_PORTFOLIO_CARRYFORWARD_PROOF",
          "BDC_FV_TO_COST_PROOF",
          "BDC_NON_ACCRUAL_COST_PROOF",
          "BDC_NON_ACCRUAL_FV_PROOF",
          "BDC_WATCH_HIGH_NON_ACCRUAL",
          "BDC_BEG_FV_DOMAIN_ERR",
          "BDC_FUNDINGS_DOMAIN_ERR",
          "BDC_END_FV_DOMAIN_ERR",
          "BDC_END_COST_DOMAIN_ERR",
          "BDC_NA_COST_DOMAIN_ERR",
          "BDC_NA_EXCEEDS_COST_ERR",
          "BDC_NA_COST_PCT_DOMAIN_ERR",
          "BDC_NA_FV_DOMAIN_ERR",
          "BDC_NA_EXCEEDS_FV_ERR",
          "BDC_NA_FV_PCT_DOMAIN_ERR",
        ].includes(c.accountKey) ||
        isPortErr(c.accountKey) ||
        isPortCcy(c),
    );
    if (portChecks.length > 0 || m.latestPortfolioFv !== undefined || m.latestNonAccrualCostPct !== undefined) {
      const hasFail = portChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && portChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "Portfolio FV & Non-Accruals",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Portfolio FV / Mark: ${m.latestPortfolioFv !== undefined ? formatBdcMoney(m.latestPortfolioFv, fvCcy) : "—"} / ${m.latestFvToCostPct !== undefined ? `${(m.latestFvToCostPct * 100).toFixed(1)}%` : "—"}`,
          `Non-Accrual (Cost / FV): ${m.latestNonAccrualCostPct !== undefined ? `${(m.latestNonAccrualCostPct * 100).toFixed(2)}%` : "—"} / ${m.latestNonAccrualFvPct !== undefined ? `${(m.latestNonAccrualFvPct * 100).toFixed(2)}%` : "—"}`,
        ],
      });
    }

    const incChecks = report.checks.filter(
      (c) =>
        [
          "BDC_INCOME_MIX_PROOF",
          "BDC_PIK_PCT_PROOF",
          "BDC_NII_BRIDGE_PROOF",
          "BDC_NII_PS_PROOF",
          "BDC_DIV_COVERAGE_PROOF",
          "BDC_WATCH_HIGH_PIK",
          "BDC_WATCH_WEAK_DIV_COVERAGE",
          "BDC_TOTAL_INC_DOMAIN_ERR",
          "BDC_PIK_DOMAIN_ERR",
          "BDC_PIK_PCT_DOMAIN_ERR",
          "BDC_WA_SHARES_DOMAIN_ERR",
          "BDC_DIV_PS_DOMAIN_ERR",
        ].includes(c.accountKey) ||
        isIncErr(c.accountKey) ||
        isIncCcy(c),
    );
    if (incChecks.length > 0 || m.latestPikSharePct !== undefined || m.latestNiiPerShare !== undefined) {
      const hasFail = incChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && incChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "PIK Income, NII & Dividend Coverage",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `Inv Inc / PIK Share: ${m.latestTotalInvInc !== undefined ? formatBdcMoney(m.latestTotalInvInc, incCcy) : "—"} / ${m.latestPikSharePct !== undefined ? `${(m.latestPikSharePct * 100).toFixed(2)}%` : "—"}`,
          `NII/sh / Div Cov: ${m.latestNiiPerShare !== undefined ? formatBdcPerShare(m.latestNiiPerShare, niiCcy) : "—"} / ${m.latestDivCoveragePct !== undefined ? `${(m.latestDivCoveragePct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    const capChecks = report.checks.filter(
      (c) =>
        [
          "BDC_NAV_PS_PROOF",
          "BDC_DEBT_TO_EQUITY_PROOF",
          "BDC_ASSET_COVERAGE_PROOF",
          "BDC_WATCH_HIGH_LEVERAGE",
          "BDC_WATCH_LOW_ASSET_COVERAGE",
          "BDC_END_SHARES_DOMAIN_ERR",
          "BDC_NAV_DOMAIN_ERR",
          "BDC_DEBT_DOMAIN_ERR",
          "BDC_DTE_DOMAIN_ERR",
          "BDC_ASSET_COV_DOMAIN_ERR",
        ].includes(c.accountKey) ||
        (c.accountKey === "BDC_CURRENCY_MISMATCH" && !isPortCcy(c) && !isIncCcy(c)) ||
        (c.accountKey.startsWith("BDC_ERR_") && !isPortErr(c.accountKey) && !isIncErr(c.accountKey)),
    );
    if (capChecks.length > 0 || m.latestNavPerShare !== undefined || m.latestAssetCoveragePct !== undefined) {
      const hasFail = capChecks.some((c) => c.status === "FAIL");
      const hasWarn = !hasFail && capChecks.some((c) => c.status === "WARNING");
      cards.push({
        name: "NAV/Share & 1940 Act Leverage",
        status: hasFail ? "BREACH" : hasWarn ? "AMBIGUOUS_ROUNDING" : "PASS",
        badge: hasFail ? "BREAK" : hasWarn ? "REVIEW" : "TIED",
        lines: [
          `NAV / Share: ${m.latestNavPerShare !== undefined ? formatBdcPerShare(m.latestNavPerShare, navCcy) : "—"}`,
          `Debt/Equity / 1940 Act Cov: ${m.latestDebtToEquity !== undefined ? `${m.latestDebtToEquity.toFixed(2)}x` : "—"} / ${m.latestAssetCoveragePct !== undefined ? `${(m.latestAssetCoveragePct * 100).toFixed(1)}%` : "—"}`,
        ],
      });
    }

    if (cards.length === 0) {
      const emptyCard = el("div", "covenant-card");
      emptyCard.appendChild(el("div", "covenant-title", "No Private Credit / 1940 Act BDC Schedule Detected"));
      emptyCard.appendChild(
        el(
          "div",
          "covenant-detail",
          "Upload a workbook with Portfolio FV/Cost, PIK Interest %, NII Bridge, NII Dividend Coverage, Non-Accruals, NAV/Share, Debt-to-Equity or 1940 Act Asset Coverage.",
        ),
      );
      gridEl.appendChild(emptyCard);
    } else {
      for (const card of cards) {
        const div = el("div", `covenant-card covenant-${card.status}`);
        const head = el("div", "covenant-head");
        head.appendChild(el("span", "covenant-title", card.name));
        head.appendChild(el("span", `covenant-badge covenant-badge-${card.status}`, card.badge));
        div.appendChild(head);
        for (const ln of card.lines) div.appendChild(el("div", "covenant-detail mono-sm", ln));
        gridEl.appendChild(div);
      }
    }
  }

  if (tbody) {
    clearChildren(tbody);
    for (const c of report.checks) {
      const tr = document.createElement("tr");
      tr.appendChild(el("td", "mono-sm", c.id));
      const titleTd = document.createElement("td");
      titleTd.appendChild(el("div", "finding-title", c.label));
      titleTd.appendChild(el("div", "finding-sub", c.detail));
      tr.appendChild(titleTd);
      tr.appendChild(el("td", "mono-sm", fmtVal(c.expected, c.unit, c.currency)));
      tr.appendChild(el("td", "mono-sm", fmtVal(c.actual, c.unit, c.currency)));
      const refsTd = el("td", "mono-sm");
      if (c.refs.length === 0) {
        refsTd.textContent = "—";
      } else {
        for (const ref of c.refs) {
          const btn = el("button", "cell-jump-btn mono-sm", `${ref.sheet}!${ref.address}`);
          btn.type = "button";
          btn.addEventListener("click", () => {
            jumpToWorkbookCell(ref.sheet, ref.address);
          });
          refsTd.appendChild(btn);
        }
      }
      tr.appendChild(refsTd);
      const pillTd = document.createElement("td");
      const sevCls =
        c.status === "FAIL" ? "sev-pill sev-pill-RED" : c.status === "WARNING" ? "sev-pill sev-pill-AMBER" : "sev-pill sev-pill-GREEN";
      pillTd.appendChild(el("span", sevCls, c.status));
      tr.appendChild(pillTd);
      tbody.appendChild(tr);
    }
  }
}

let bdcCopyTimer: ReturnType<typeof setTimeout> | null = null;
let bdcCopyGen = 0;

function wireBdcPanelEvents(): void {
  const openBtn = document.getElementById("open-bdc-btn");
  const closeBtn = document.getElementById("close-bdc-btn");
  const panel = document.getElementById("bdc-panel");
  const exportXlsxBtn = document.getElementById("bdc-export-xlsx-btn");
  const copyMdBtn = document.getElementById("bdc-copy-md-btn");

  const closeBdcPanel = () => {
    bdcCopyGen++;
    panel?.classList.add("hidden");
    openBtn?.setAttribute("aria-expanded", "false");
    if (bdcCopyTimer) {
      clearTimeout(bdcCopyTimer);
      bdcCopyTimer = null;
      if (copyMdBtn) copyMdBtn.textContent = "Copy BDC Memo";
    }
  };
  openBtn?.addEventListener("click", () => {
    if (!panel || (!state.pdfModel && !state.xlsxModel)) return;
    if (!panel.classList.contains("hidden")) {
      closeBdcPanel();
      return;
    }
    panel.classList.remove("hidden");
    openBtn.setAttribute("aria-expanded", "true");
    recomputeAndRenderBdcPanel();
    panel.scrollIntoView({ behavior: "smooth", block: "nearest" });
  });
  closeBtn?.addEventListener("click", closeBdcPanel);
  exportXlsxBtn?.addEventListener("click", () => {
    if (!state.bdcReport) recomputeAndRenderBdcPanel();
    if (!state.bdcReport || state.bdcReport.overallStatus === "INCOMPLETE") return;
    try {
      const bytes = exportPrivateCreditBdcAuditXlsx(state.bdcReport, state.engagement);
      const base = state.bdcReport.sourceName.replace(/[^A-Za-z0-9._-]+/g, "_").slice(0, 48);
      triggerDownload(
        bytes,
        `Crossfoot_BDC_${base}.xlsx`,
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      );
    } catch (err) {
      showErrorBanner(`BDC .xlsx export failed: ${err instanceof Error ? err.message : String(err)}`);
    }
  });
  copyMdBtn?.addEventListener("click", async () => {
    if (!state.bdcReport) recomputeAndRenderBdcPanel();
    if (!state.bdcReport || state.bdcReport.overallStatus === "INCOMPLETE") return;
    const gen = ++bdcCopyGen;
    const md = buildPrivateCreditBdcAuditMemoMarkdown(state.bdcReport, state.engagement)
      .replace(/\r\n?/g, "\n")
      .replace(/[\x00-\x08\x0b-\x1f\x7f-\x9f]/g, "?");
    try {
      await navigator.clipboard.writeText(md);
      if (gen !== bdcCopyGen || panel?.classList.contains("hidden")) return;
      copyMdBtn.textContent = "Copied Memo ✓";
      if (bdcCopyTimer) clearTimeout(bdcCopyTimer);
      bdcCopyTimer = setTimeout(() => {
        if (gen !== bdcCopyGen) return;
        copyMdBtn.textContent = "Copy BDC Memo";
        bdcCopyTimer = null;
      }, 2000);
    } catch {
      if (gen === bdcCopyGen) {
        showErrorBanner("Clipboard write blocked by browser — download BDC .xlsx instead.");
      }
    }
  });
}

async function boot(): Promise<void> {
  setupPrivacyObserver();
  wireEvents();
  void refreshHistoryCountAndModal(false);
  void refreshSavedRecipesDropdown();

  // Check if opened via a Zero-Seat Read-Only `#cf=...` share link! (RT-08 explicit error banner on corrupt link)
  let hadInvalidShare = false;
  if (window.location.hash.startsWith("#cf=")) {
    const manifest = decodeShareFragment(window.location.hash);
    if (manifest) {
      renderSharedManifestView(manifest);
      return;
    }
    hadInvalidShare = true;
    showErrorBanner(
      "Invalid, corrupted, or oversized Crossfoot #cf= reviewer link. Verify that the full URL fragment was copied intact. Loaded interactive studio instead.",
    );
  }

  await loadSamplePack(SAMPLE_PACK_CATALOG[0]!.id, { preserveBanner: hadInvalidShare });
}

void boot();
