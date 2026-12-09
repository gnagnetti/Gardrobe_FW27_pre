export type MarketArea = 'all' | 'russia_cis' | 'russia_bosco' | 'row';

export interface RefRow {
  gr: string;
  look: string;
  model: string;
  specifica: string;
  colorCode: string;
  styleNumber: string;
  rawStyleNumber?: string;
  rawColorCode?: string;
  key: string;
  order: number;
  photo: string;
  lookPhoto: string;
  isAccessory: boolean;
  styleTag: string;
  drop?: string;
  macroAnalisi?: string;
  sottogruppo?: string;
}

export interface OrderRow {
  styleNumber: string;
  rawStyleNumber?: string;
  colorCode: string;
  altColorCode?: string;
  key: string;
  styleName: string;
  colorName: string;
  units: number;
  value: number;
  origValue: number;
  retailer: string;
  category: string;
  subcategory: string;
  country: string;
  image: string;
  styleTag: string;
  drop?: string;
  macroAnalisi?: string;
  sottogruppo?: string;
  sizeUnits?: Record<string, number>;
  retailValue?: number;
  season?: string;
}

export interface SourceOrderFileStat {
  fileName: string;
  fileRows: number;
  parsedRows: number;
  units: number;
  value: number;
  declaredUnits?: number | null;
  declaredValue?: number | null;
  declaredMatch?: boolean | null;
  valueSource?: string;
  verificationAttempts?: number;
}

export interface OrderStats {
  fileRows: number;
  parsedRows: number;
  fileUnits: number;
  fileValue: number;
  sourceFiles?: SourceOrderFileStat[];
}

export interface OrderReportReconciliation {
  sourceFiles: SourceOrderFileStat[];
  attachedFilesCount: number;
  attachedUnits: number;
  attachedValue: number;
  loadedOrdersUnits: number;
  loadedOrdersValue: number;
  scopeOrdersUnits: number;
  scopeOrdersValue: number;
  isMarketFiltered: boolean;
  reportBUnits: number;
  reportBValue: number;
  reportCUnits: number;
  reportCValue: number;
  reportAUnits: number;
  reportAValue: number;
  reportAExcludedAccessoriesUnits: number;
  reportAExcludedAccessoriesValue: number;
  unitsDeltaB: number;
  valueDeltaB: number;
  unitsDeltaC: number;
  valueDeltaC: number;
  unitsDeltaA: number;
  valueDeltaA: number;
  declaredMismatchFiles: string[];
  exactMatchAttachedVsReport: boolean;
  exactMatchScopeVsReport: boolean;
  exactMatchAll: boolean;
}

export interface LookItem {
  ref: RefRow;
  units: number;
  value: number;
  matched: boolean;
}

export interface LookAnalysis {
  look: string;
  gr: string;
  fotolook: string;
  lookPhoto: string;
  items: LookItem[];
  apparelTotal: number;
  apparelMatched: number;
  completeness: number;
  units: number;
  value: number;
  missing: LookItem[];
}

export interface GarderobeAnalysis {
  gr: string;
  looks: LookAnalysis[];
  completeLooks: number;
  completeness: number;
  units: number;
  value: number;
}

export interface UnmatchedStyleSummary {
  key: string;
  styleName: string;
  styleNumber: string;
  colorName: string;
  category: string;
  image: string;
  units: number;
  value: number;
  reason: string;
}

export type CustomMappingTarget =
  | {type: 'look'; look: string}
  | {type: 'commercial'};

export type CustomMappingMap = Record<string, CustomMappingTarget>;

export type LookPhotoMap = Record<string, string>;

export interface CollectionAnalysis {
  garderobes: GarderobeAnalysis[];
  looks: LookAnalysis[];
  overallCompleteness: number;
  completeLooks: number;
  totalLooks: number;
  units: number;
  value: number;
  retailers: number;
  matchedUnits: number;
  matchedValue: number;
  unmatchedItems: UnmatchedStyleSummary[];
}

export interface CategoryStat {
  name: string;
  units: number;
  value: number;
}

export interface SanityReport {
  fileRows: number;
  parsedRows: number;
  fileUnits: number;
  parsedUnits: number;
  fileValue: number;
  parsedValue: number;
  matchedUnits: number;
  unmatchedUnits: number;
  unmatchedItems: UnmatchedStyleSummary[];
  areaUnits: number;
  areaValue: number;
  areaSumMatchesTotal: boolean;
  sourceFiles?: SourceOrderFileStat[];
  ok: boolean;
}

export interface StyleStat {
  styleName: string;
  styleNumber: string;
  gr: string;
  image: string;
  units: number;
  value: number;
  share: number;
}

export interface StyleColorStat {
  styleName: string;
  styleNumber: string;
  colorName: string;
  label: string;
  gr: string;
  image: string;
  units: number;
  value: number;
  share: number;
}

export interface StyleTagItem {
  key: string;
  model: string;
  category: string;
  color: string;
  photo: string;
  tags: string[];
  units: number;
  value: number;
}

export interface ReportTableRow {
  id: string;
  image: string;
  variant?: 'separator' | 'total';
  cells: Array<string | number>;
}

export interface ReportTableData {
  title: string;
  columns: string[];
  rows: ReportTableRow[];
}

export type PmColorClass = 'carryover' | 'fashion';
export type PmRiskLevel = 'high' | 'medium' | 'low';

export interface SellOutColumnMap {
  category: string;
  modelFit: string;
  color: string;
  size: string;
  purchased: string;
  sold: string;
  soldFullPrice?: string;
  stock: string;
  retailPrice?: string;
  costPrice?: string;
  season?: string;
  saleWeek?: string;
  store?: string;
}

export interface SellOutParsedDataset {
  fileName: string;
  headers: string[];
  rows: Array<Record<string, unknown>>;
  mapping: SellOutColumnMap;
}

export interface SellOutRow {
  category: string;
  modelFit: string;
  color: string;
  size: string;
  purchased: number;
  sold: number;
  soldFullPrice?: number;
  stock: number;
  retailPrice?: number;
  costPrice?: number;
  season?: string;
  saleWeek?: number;
  store?: string;
}

export type BenchmarkCategory =
  | 'Maglieria'
  | 'Capispalla'
  | 'Abiti/Cerimonia'
  | 'Pantaloni/Gonne'
  | 'Calzature'
  | 'Accessori/Taglia Unica';

export type BenchmarkScale =
  | 'Alfanumerica (XS-XL)'
  | 'Numerica (38-50)'
  | 'Taglia Unica (U)'
  | 'Calzature (35-41)';

export interface HistoricalCurveRow {
  codiceNegozio: string;
  nomePuntoVendita: string;
  categoriaMerceologica: string;
  scalaTaglie: string;
  taglia: string;
  sellInPz: number;
  venduto0112Pz: number;
  giacenzaAttualePz: number;
  sellOutPct: number | null; // null when "ND"
  mediaCategoriaSellOutPct: number;
  curvaAttualePct: number;
  nuovaCurvaConsigliataPct: number;
  deltaPct: number;
  azioneBuyer: string;
  ordineSimulatoPz: number;
}

export interface HistoricalBenchmarkState {
  rows: HistoricalCurveRow[];
  fileName: string;
  cutOffLabel: string;
  isDefault: boolean;
  isCleared: boolean;
}

export interface AuditOrderRow {
  codiceNegozio: string;
  nomePuntoVendita: string;
  categoriaMerceologica: string;
  scalaTaglie: string;
  taglia: string;
  quantitaOrdinataPz: number;
  valoreAcquisto?: number;
}

export type AuditRowStatus = 'allineato' | 'sovra_ordinato' | 'sotto_ordinato';

export interface AuditRowResult {
  id: string;
  codiceNegozio: string;
  nomePuntoVendita: string;
  benchmarkStoreCode: string;
  categoriaMerceologica: string;
  scalaTaglie: string;
  taglia: string;
  sellInStorico: number;
  vendutoStorico: number;
  giacenzaStorica: number;
  sellOutPct: number | null;
  mediaCategoriaSellOutPct: number | null;
  curvaStoricaPct: number;
  curvaConsigliataPct: number;
  azioneBuyer: string;
  quantitaOrdineCaricato: number;
  valoreStimatoOrdine: number;
  quotaOrdinePct: number;
  pezziIdeali: number;
  deltaPezzi: number;
  scostamentoConsigliataPp: number;
  scostamentoStoricaPp: number;
  status: AuditRowStatus;
  suggestedAction: string;
  conflictType: 'none' | 'expand_on_cut' | 'short_on_boost';
  conflictReason: string | null;
  isAnomaly: boolean;
  anomalyReason: string | null;
  hasHistoricalRow: boolean;
}

export interface AuditGroupSummary {
  groupKey: string;
  codiceNegozio: string;
  nomePuntoVendita: string;
  categoriaMerceologica: string;
  scalaTaglie: string;
  orderUnits: number;
  orderValue: number;
  historicalSellInUnits: number;
  alignmentScore: number; // 0-100
  overBuyUnits: number;
  underBuyUnits: number;
  conflictCount: number;
  anomalyCount: number;
  status: AuditRowStatus;
  rows: AuditRowResult[];
}

export interface AuditMatrixCell {
  codiceNegozio: string;
  nomePuntoVendita: string;
  categoriaMerceologica: string;
  orderUnits: number;
  historicalSellInUnits: number;
  alignmentScore: number;
  deltaUnitsNet: number;
  overBuyUnits: number;
  underBuyUnits: number;
  conflictCount: number;
  status: 'green' | 'amber' | 'red';
}

export interface AuditAnomalyAlert {
  id: string;
  codiceNegozio: string;
  nomePuntoVendita: string;
  categoriaMerceologica: string;
  scalaTaglie: string;
  taglia: string;
  sellInPz: number;
  vendutoPz: number;
  azioneBuyer: string;
  severity: 'critical' | 'warning';
  kind: 'transfer' | 'verifica_stock' | 'low_sample';
  message: string;
}

export interface AuditAnalysisResult {
  mode: 'benchmark' | 'standalone';
  rows: AuditRowResult[];
  groups: AuditGroupSummary[];
  matrixCells: AuditMatrixCell[];
  storeList: Array<{code: string; name: string}>;
  categoryList: string[];
  scaleList: string[];
  anomalies: AuditAnomalyAlert[];
  kpis: {
    totalOrderedUnits: number;
    totalOrderedValue: number;
    totalHistoricalSellIn: number;
    globalAlignmentScore: number;
    overBuyingUnits: number;
    overBuyingValue: number;
    underBuyingUnits: number;
    underBuyingValue: number;
    conflictCount: number;
    alignedRowsCount: number;
    totalRowsCount: number;
  };
}


