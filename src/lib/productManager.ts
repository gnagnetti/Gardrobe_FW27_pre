import {analyzeCollection, compareLooksForDisplay} from './analysis';
import {resolveTruthItemPhoto} from './defaultItemPhotos';
import {DEFAULT_LOOK_PHOTOS} from './defaultLookPhotos';
import {
  CATALOG_BENCHMARK_COUNTS,
  MACRO_ANALISI_CATALOG,
  MACRO_ANALISI_ORDER,
  normalizeMacroAnalisiValue,
  RECOMMENDED_TOP_BOTTOM_RATIO_TARGET,
  RECOMMENDED_TOP_BOTTOM_SKU_RATIO,
  resolveLuisaColorCode,
  resolveMacroAnalisi,
  type MacroAnalisiCategory,
} from './macroAnalisiDb';
import {cleanStr, parseNumericValue} from './parsers';
import {
  PM_CATEGORY_LABELS,
  PM_COPY,
  PM_MACRO_BLOCK_LABELS,
  type PmLang,
} from './pmI18n';
import type {
  CollectionAnalysis,
  OrderRow,
  PmColorClass,
  PmRiskLevel,
  RefRow,
  SellOutParsedDataset,
  SellOutRow,
} from '../types/garderobe';

export const CANONICAL_SIZES = ['38', '40', '42', '44', '46', '48', '50'] as const;
export type CanonicalSize = (typeof CANONICAL_SIZES)[number];

export const SIZE_DISPLAY_LABELS: Record<CanonicalSize, string> = {
  '38': '38 (XS)',
  '40': '40 (XS)',
  '42': '42 (S)',
  '44': '44 (S)',
  '46': '46 (M)',
  '48': '48 (L)',
  '50': '50 (XL)',
};

export type IdealCurvePreset =
  | 'all'
  | 'extrafine'
  | 'outerwear'
  | 'giacche'
  | 'abiti'
  | 'trousers'
  | 'gonne'
  | 'camicie';

export interface IdealCurveConfig {
  preset: IdealCurvePreset;
  centralBoost: number; // -8 to +12 percentage points on 46 (M) - 48 (L)
  tailTrim: number; // -4 to +6 percentage points on wings (38-40 XS, 50 XL)
}

export interface SpecificaOption {
  id: string;
  label: string;
  preset: IdealCurvePreset;
  units: number;
}

export interface SizeCurvePoint {
  size: CanonicalSize;
  sizeLabel: string;
  actualUnits: number;
  actualPct: number;
  idealPct: number;
  sellOutUnits: number;
  sellOutPct: number | null;
  activeBenchmarkPct: number;
  deltaPct: number;
}

export interface SizeCurveAnalysis {
  points: SizeCurvePoint[];
  totalUnits: number;
  totalValue: number;
  hasExplicitSizeData: boolean;
  hasSellOutBenchmark: boolean;
  coreSizeActualPct: number; // Taglia 46 (M)
  coreSizeBenchmarkPct: number;
  centralBandActualPct: number; // 44-48 (S/M/L) combined
  centralBandBenchmarkPct: number;
  suggestedExtraOnCore: number;
  alerts: Array<{
    severity: 'critical' | 'warning' | 'ok';
    title: string;
    detail: string;
  }>;
}

export type MacroBlockId =
  | 'blocco1'
  | 'blocco2'
  | 'blocco3'
  | 'blocco4'
  | 'blocco5'
  | 'blocco6'
  | 'blocco7'
  | 'blocco8'
  | 'blocco9'
  | 'unclassified';

export interface MacroBlockMeta {
  id: MacroBlockId;
  order: number;
  code: string;
  title: string;
  shortTitle: string;
  defaultClass: PmColorClass | 'metal' | 'unclassified';
  swatchHex: string;
}

export const MACRO_BLOCKS: MacroBlockMeta[] = [
  {
    id: 'blocco1',
    order: 1,
    code: 'Blocco 1',
    title: 'Blocco 1 — Neri & Antracite',
    shortTitle: 'B1 · Neri',
    defaultClass: 'carryover',
    swatchHex: '#111111',
  },
  {
    id: 'blocco2',
    order: 2,
    code: 'Blocco 2',
    title: 'Blocco 2 — Blu & Celesti',
    shortTitle: 'B2 · Blu',
    defaultClass: 'carryover',
    swatchHex: '#1D4ED8',
  },
  {
    id: 'blocco3',
    order: 3,
    code: 'Blocco 3',
    title: 'Blocco 3 — Grigi, Stone & Melange',
    shortTitle: 'B3 · Grigi',
    defaultClass: 'carryover',
    swatchHex: '#7A7F87',
  },
  {
    id: 'blocco4',
    order: 4,
    code: 'Blocco 4',
    title: 'Blocco 4 — Cammelli, Beige, Panna & Tortora',
    shortTitle: 'B4 · Cammelli',
    defaultClass: 'carryover',
    swatchHex: '#D1B894',
  },
  {
    id: 'blocco5',
    order: 5,
    code: 'Blocco 5',
    title: 'Blocco 5 — Marroni, Fango & Terre',
    shortTitle: 'B5 · Terre',
    defaultClass: 'carryover',
    swatchHex: '#6E4327',
  },
  {
    id: 'blocco6',
    order: 6,
    code: 'Blocco 6',
    title: 'Blocco 6 — Verdi & Muschio',
    shortTitle: 'B6 · Verdi',
    defaultClass: 'fashion',
    swatchHex: '#15803D',
  },
  {
    id: 'blocco7',
    order: 7,
    code: 'Blocco 7',
    title: 'Blocco 7 — Rossi, Bordeaux, Prugna & Ruggine',
    shortTitle: 'B7 · Rossi/Prugna',
    defaultClass: 'fashion',
    swatchHex: '#991B1B',
  },
  {
    id: 'blocco8',
    order: 8,
    code: 'Blocco 8',
    title: 'Blocco 8 — Gialli, Senape & Fantasie',
    shortTitle: 'B8 · Gialli/Fantasie',
    defaultClass: 'fashion',
    swatchHex: '#D49B27',
  },
  {
    id: 'unclassified',
    order: 9,
    code: 'Altro',
    title: 'Altro / Da Classificare',
    shortTitle: 'Da Classificare',
    defaultClass: 'unclassified',
    swatchHex: '#D97706',
  },
  {
    id: 'blocco9',
    order: 10,
    code: 'Blocco 9',
    title: 'Blocco 9 — Accessori & Metalli',
    shortTitle: 'B9 · Metalli',
    defaultClass: 'metal',
    swatchHex: '#B68D4C',
  },
];

const MACRO_BLOCK_BY_ID = new Map<MacroBlockId, MacroBlockMeta>(
  MACRO_BLOCKS.map((b) => [b.id, b]),
);

export interface ColorMatrixEntry {
  id: string;
  colorName: string;
  normalizedPrimary: string;
  colorCode: string;
  macroBlockId: MacroBlockId;
  macroBlockOrder: number;
  macroBlockTitle: string;
  macroBlockShortTitle: string;
  swatchHex: string;
  clusterSwatchHex: string;
  classification: PmColorClass | 'metal' | 'unclassified';
  isAutoUnclassified: boolean;
  isOverridden: boolean;
  skuCount: number;
  units: number;
  value: number;
  budgetSharePct: number;
  sellOutPurchased?: number;
  sellOutSold?: number;
  sellThroughPct?: number;
  lowCoverageAlert: boolean;
}

export interface MacroBlockSummary {
  id: MacroBlockId;
  order: number;
  code: string;
  title: string;
  shortTitle: string;
  swatchHex: string;
  defaultClass: PmColorClass | 'metal' | 'unclassified';
  isMetalBlock: boolean;
  isUnclassifiedBlock: boolean;
  classificationState: PmColorClass | 'mixed' | 'metal' | 'unclassified';
  skuCount: number;
  colorCount: number;
  units: number;
  value: number;
  budgetSharePct: number;
  carryOverBudget: number;
  fashionBudget: number;
  carryOverUnits: number;
  fashionUnits: number;
  sellOutPurchased: number;
  sellOutSoldFullPrice: number;
  sellOutFullPricePct: number | null;
  entries: ColorMatrixEntry[];
}

export interface ColorMatrixAnalysis {
  entries: ColorMatrixEntry[];
  macroBlocks: MacroBlockSummary[];
  metalSummary: {
    units: number;
    value: number;
    skuCount: number;
    colorCount: number;
  };
  unclassifiedSummary: {
    units: number;
    value: number;
    skuCount: number;
    colorCount: number;
  };
  totalBudget: number;
  textileBudget: number;
  totalUnits: number;
  textileUnits: number;
  carryOverBudget: number;
  carryOverUnits: number;
  carryOverPct: number;
  fashionBudget: number;
  fashionUnits: number;
  fashionPct: number;
  trafficLight: {
    status: 'green' | 'yellow' | 'red';
    label: string;
    summary: string;
  };
  stackedByBlock: Array<{
    blockId: MacroBlockId;
    group: string;
    swatchHex: string;
    carryOverBudget: number;
    fashionBudget: number;
    carryOverUnits: number;
    fashionUnits: number;
    sellOutPurchased: number;
    sellOutSoldFullPrice: number;
    sellOutFullPricePct: number | null;
  }>;
  sellOutByBlock: Array<{
    blockId: MacroBlockId;
    group: string;
    title: string;
    swatchHex: string;
    purchased: number;
    soldFullPrice: number;
    sellOutPct: number;
  }>;
  hasSellOutData: boolean;
  totalSellOutPurchased: number;
  totalSellOutSoldFullPrice: number;
  totalSellOutFullPricePct: number | null;
  stackedByGroup: Array<{
    group: string;
    carryOverBudget: number;
    fashionBudget: number;
    carryOverUnits: number;
    fashionUnits: number;
  }>;
  clusteredEntries: ColorMatrixEntry[];
}

export interface SkuDepthItem {
  skuKey: string;
  styleName: string;
  styleNumber: string;
  colorName: string;
  categoryLabel: string;
  image: string;
  gr: string;
  units: number;
  value: number;
  optionVariants: number;
  avgDepthPerSize: number;
  size46Qty: number;
  size48Qty: number;
  centralQtyAvg: number;
  risk: PmRiskLevel;
  isIconic: boolean;
  sellThroughPct?: number;
  recommendation: string;
}

export interface DepthAssortmentAnalysis {
  skus: SkuDepthItem[];
  totalSkus: number;
  totalStyles: number;
  totalUnits: number;
  totalValue: number;
  avgDepthGlobal: number;
  highRiskCount: number;
  mediumRiskCount: number;
  lowRiskCount: number;
  iconicCount: number;
  highRiskValueSharePct: number;
  hasSellOutIconics: boolean;
}

export interface WhatIfSimulationResult {
  cutPercent: number;
  skusCutCount: number;
  skusRemainingCount: number;
  freedBudget: number;
  freedUnits: number;
  beforeAvgDepthIconic: number;
  afterAvgDepthIconic: number;
  beforeHighRiskCount: number;
  afterHighRiskCount: number;
  cutSkus: SkuDepthItem[];
  boostedIconics: Array<{
    skuKey: string;
    styleName: string;
    colorName: string;
    beforeUnits: number;
    addedUnits: number;
    afterUnits: number;
    addedBudget: number;
    afterCentralDepth: number;
  }>;
}

const SIZE_SYNONYMS: Record<string, CanonicalSize> = {
  '36': '38',
  '38': '38',
  XXS: '38',
  '40': '40',
  XS: '40',
  '42': '42',
  '44': '44',
  S: '42',
  '46': '46',
  M: '46',
  '48': '48',
  L: '48',
  '50': '50',
  XL: '50',
  '52': '50',
  '54': '50',
  '56': '50',
  '58': '50',
  '60': '50',
  XXL: '50',
  '2XL': '50',
  XXXL: '50',
  '3XL': '50',
};

function resolveSizeShares(raw: string): Array<{size: CanonicalSize; weight: number}> {
  const token = raw.trim().toUpperCase().replace(/^IT\s*|^EU\s*/i, '');
  if (token === 'XS' || token === '38-40' || token === '38/40') {
    return [
      {size: '38', weight: 0.45},
      {size: '40', weight: 0.55},
    ];
  }
  if (token === 'S' || token === '42-44' || token === '42/44') {
    return [
      {size: '42', weight: 0.45},
      {size: '44', weight: 0.55},
    ];
  }
  if (token === 'S/M' || token === 'SM' || token === 'S-M') {
    return [
      {size: '44', weight: 0.5},
      {size: '46', weight: 0.5},
    ];
  }
  if (token === 'M/L' || token === 'ML' || token === 'M-L') {
    return [
      {size: '46', weight: 0.5},
      {size: '48', weight: 0.5},
    ];
  }
  if (token === 'L/XL' || token === 'L-XL') {
    return [
      {size: '48', weight: 0.5},
      {size: '50', weight: 0.5},
    ];
  }
  if (SIZE_SYNONYMS[token]) return [{size: SIZE_SYNONYMS[token], weight: 1}];
  const digits = token.match(/\d{2}/)?.[0];
  if (digits && SIZE_SYNONYMS[digits]) {
    return [{size: SIZE_SYNONYMS[digits], weight: 1}];
  }
  return [];
}

export function normalizeCanonicalSize(raw: string): CanonicalSize | null {
  const token = raw.trim().toUpperCase().replace(/^IT\s*|^EU\s*/i, '');
  if (SIZE_SYNONYMS[token]) return SIZE_SYNONYMS[token];
  const digits = token.match(/\d{2}/)?.[0];
  if (digits && SIZE_SYNONYMS[digits]) return SIZE_SYNONYMS[digits];
  return null;
}

const PRESET_CURVES: Record<IdealCurvePreset, Record<CanonicalSize, number>> = {
  // Scala 38/40 XS · 42/44 S · 46 M · 48 L · 50 XL — picco extra-fine su 46 (M) e 44-48
  all: {'38': 4, '40': 9, '42': 16, '44': 21, '46': 26, '48': 18, '50': 6},
  extrafine: {'38': 4, '40': 9, '42': 15, '44': 20, '46': 28, '48': 18, '50': 6},
  outerwear: {'38': 3, '40': 8, '42': 14, '44': 19, '46': 27, '48': 21, '50': 8},
  giacche: {'38': 4, '40': 9, '42': 16, '44': 21, '46': 26, '48': 18, '50': 6},
  abiti: {'38': 5, '40': 11, '42': 18, '44': 22, '46': 24, '48': 15, '50': 5},
  trousers: {'38': 4, '40': 10, '42': 17, '44': 21, '46': 26, '48': 16, '50': 6},
  gonne: {'38': 6, '40': 12, '42': 19, '44': 22, '46': 23, '48': 13, '50': 5},
  camicie: {'38': 5, '40': 10, '42': 17, '44': 22, '46': 25, '48': 16, '50': 5},
};

export type ClassifiedPmCategory =
  | 'maglieria'
  | 'capispalla'
  | 'giacche'
  | 'abiti'
  | 'pantaloni'
  | 'altro';

const CATEGORY_DISTRIBUTIONS: Record<
  Exclude<ClassifiedPmCategory, 'altro'> | 'all',
  Record<CanonicalSize, number>
> = {
  all: {'38': 5, '40': 10, '42': 16, '44': 21, '46': 25, '48': 17, '50': 6},
  maglieria: {'38': 5, '40': 10, '42': 17, '44': 21, '46': 24, '48': 17, '50': 6},
  capispalla: {'38': 4, '40': 9, '42': 15, '44': 20, '46': 26, '48': 19, '50': 7},
  giacche: {'38': 4, '40': 9, '42': 16, '44': 21, '46': 26, '48': 18, '50': 6},
  abiti: {'38': 5, '40': 11, '42': 18, '44': 22, '46': 24, '48': 15, '50': 5},
  pantaloni: {'38': 5, '40': 11, '42': 18, '44': 22, '46': 24, '48': 15, '50': 5},
};

export function buildIdealCurve(
  cfg: IdealCurveConfig = {preset: 'all', centralBoost: 0, tailTrim: 0},
): Record<CanonicalSize, number> {
  const safeCfg = cfg ?? {preset: 'all', centralBoost: 0, tailTrim: 0};
  const base = {...(PRESET_CURVES[safeCfg.preset] ?? PRESET_CURVES.all)};
  const raw: Record<CanonicalSize, number> = {
    '38': Math.max(0.5, base['38'] - safeCfg.tailTrim * 0.3),
    '40': Math.max(1.5, base['40'] - safeCfg.tailTrim * 0.35),
    '42': Math.max(4, base['42'] - safeCfg.centralBoost * 0.25),
    '44': Math.max(6, base['44'] - safeCfg.centralBoost * 0.15),
    '46': Math.max(12, base['46'] + safeCfg.centralBoost * 0.65),
    '48': Math.max(6, base['48'] + safeCfg.centralBoost * 0.35),
    '50': Math.max(1, base['50'] - safeCfg.tailTrim * 0.35),
  };
  const sum = CANONICAL_SIZES.reduce((acc, s) => acc + raw[s], 0) || 100;
  const normalized = {} as Record<CanonicalSize, number>;
  for (const s of CANONICAL_SIZES) {
    normalized[s] = (raw[s] / sum) * 100;
  }
  return normalized;
}

export function classifyPmCategory(
  category: string,
  subcategory = '',
  spec = '',
): ClassifiedPmCategory {
  const text = `${spec} ${subcategory} ${category}`.toLowerCase();
  if (
    /(borsa|borse|bag|bags|handbag|cintura|belt|calzatur|scarpa|scarpe|shoe|gioiell|accessor|foulard|sciarpa|scarf|scarves|cappello|occhiali|sunglasses|portafoglio|leather good|necklace|bracelet|earring|brooch|ring|braccial|orecchin|collan|anell|spilla)/.test(
      text,
    )
  ) {
    return 'altro';
  }
  if (/(giacc|jacket|blazer|waistcoat|vest|tailleur|bolero|spolverin)/.test(text)) {
    return 'giacche';
  }
  if (/(abito|abiti|dress|gown|jumpsuit|tuta|vestit|caftan|kaftan)/.test(text)) {
    return 'abiti';
  }
  if (
    /(capispal|outerwear|cappott|coat|overcoat|trench|pea coat|caban|parka|soprabit|piumin|mantell|cape|mantle|shearling|montone|pelliccia)/.test(
      text,
    )
  ) {
    return 'capispalla';
  }
  if (/(pantalon|trouser|pant|gonna|skirt|shorts|bermuda|denim|jeans|culotte)/.test(text)) {
    return 'pantaloni';
  }
  if (
    /(magli|knit|pullover|cardigan|polo|dolcevit|cashmere|sweater|gilet|t-shirt|felpa|turtleneck|blouse|shirt|camicia|top|twin)/.test(
      text,
    )
  ) {
    return 'maglieria';
  }
  return 'maglieria';
}

export function normalizeSpecKey(raw: string): string {
  return raw.trim().toLowerCase().replace(/\s+/g, ' ');
}

function formatSpecLabel(raw: string): string {
  const cleaned = raw.trim().replace(/\s+/g, ' ');
  if (!cleaned) return '';
  if (cleaned === cleaned.toUpperCase()) {
    return cleaned
      .toLowerCase()
      .replace(/(^|[-\s/])(\p{L})/gu, (_m, sep: string, ch: string) => `${sep}${ch.toUpperCase()}`);
  }
  return cleaned;
}

export function inferPresetFromSpec(spec: string): IdealCurvePreset {
  const key = normalizeSpecKey(spec);
  if (!key || key === 'all' || key === 'tutte le specifiche') return 'all';
  if (/(abito|abiti|dress|gown|jumpsuit|tuta|vestit|caftan|kaftan)/.test(key)) {
    return 'abiti';
  }
  if (/(gonna|gonne|skirt)/.test(key)) {
    return 'gonne';
  }
  if (/(camic|blus|shirt|top|polo|tee|t-shirt)/.test(key)) {
    return 'camicie';
  }
  if (/(pantalon|trouser|pant|denim|jeans|culotte|shorts|bermuda)/.test(key)) {
    return 'trousers';
  }
  if (/(giacc|jacket|blazer|waistcoat|vest|tailleur|bolero|spolverin)/.test(key)) {
    return 'giacche';
  }
  if (
    /(capispal|outerwear|cappott|coat|overcoat|trench|pea coat|caban|parka|soprabit|piumin|mantell|cape|mantle|shearling|montone|pelliccia)/.test(
      key,
    )
  ) {
    return 'outerwear';
  }
  return 'extrafine';
}

function resolveOrderSpecRaw(o: OrderRow, ref?: RefRow): string {
  const refSpec = cleanStr(ref?.specifica);
  if (refSpec && refSpec !== '—') return refSpec;
  const sub = cleanStr(o.subcategory);
  if (sub && sub !== '—') return sub;
  const cat = cleanStr(o.category);
  if (cat && cat !== '—') return cat;
  return '';
}

function isPureUnsizedAccessory(o: OrderRow, ref?: RefRow): boolean {
  const hasExplicitSizes = Boolean(o.sizeUnits && Object.keys(o.sizeUnits).length > 0);
  if (hasExplicitSizes) return false;
  if (ref?.isAccessory) return true;
  return classifyPmCategory(o.category, o.subcategory, ref?.specifica ?? '') === 'altro';
}

export function extractSpecificheOptions(
  orders: OrderRow[],
  refRows: RefRow[],
  lang: PmLang = 'it',
): SpecificaOption[] {
  const refByKey = new Map<string, RefRow>();
  const refByStyle = new Map<string, RefRow>();
  for (const ref of refRows) {
    if (ref.key && !refByKey.has(ref.key)) refByKey.set(ref.key, ref);
    if (ref.styleNumber && !refByStyle.has(ref.styleNumber)) {
      refByStyle.set(ref.styleNumber, ref);
    }
  }

  const map = new Map<string, SpecificaOption>();
  let totalApparelUnits = 0;

  for (const ref of refRows) {
    if (ref.isAccessory) continue;
    const raw = cleanStr(ref.specifica);
    if (!raw || raw === '—') continue;
    if (classifyPmCategory('', '', raw) === 'altro') continue;
    const id = normalizeSpecKey(raw);
    if (!map.has(id)) {
      map.set(id, {
        id,
        label: formatSpecLabel(raw),
        preset: inferPresetFromSpec(raw),
        units: 0,
      });
    }
  }

  for (const o of orders) {
    const ref = refByKey.get(o.key) ?? refByStyle.get(o.styleNumber);
    if (isPureUnsizedAccessory(o, ref)) continue;
    totalApparelUnits += o.units;

    const raw = resolveOrderSpecRaw(o, ref);
    if (!raw) continue;
    const id = normalizeSpecKey(raw);
    const existing = map.get(id);
    if (existing) {
      existing.units += o.units;
    } else {
      map.set(id, {
        id,
        label: formatSpecLabel(raw),
        preset: inferPresetFromSpec(raw),
        units: o.units,
      });
    }
  }

  let items = [...map.values()].sort((a, b) =>
    a.label.localeCompare(b.label, lang, {sensitivity: 'base'}),
  );

  if (items.length === 0) {
    const cats = PM_CATEGORY_LABELS[lang];
    items = [
      {id: 'maglieria', label: cats.maglieria, preset: 'extrafine', units: 0},
      {id: 'capispalla', label: cats.capispalla, preset: 'outerwear', units: 0},
      {id: 'giacche', label: cats.giacche, preset: 'giacche', units: 0},
      {id: 'abiti', label: cats.abiti, preset: 'abiti', units: 0},
      {id: 'pantaloni', label: cats.pantaloni, preset: 'trousers', units: 0},
    ];
  }

  return [
    {
      id: 'all',
      label: PM_COPY[lang].specAll,
      preset: 'all',
      units: totalApparelUnits,
    },
    ...items,
  ];
}

export function extractSellOutRows(dataset: SellOutParsedDataset | null): SellOutRow[] {
  if (!dataset) return [];
  const {mapping, rows} = dataset;
  const out: SellOutRow[] = [];
  for (const r of rows) {
    const category = mapping.category ? cleanStr(r[mapping.category]) : '';
    const modelFit = mapping.modelFit ? cleanStr(r[mapping.modelFit]) : '';
    const color = mapping.color ? cleanStr(r[mapping.color]) : '';
    const size = mapping.size ? cleanStr(r[mapping.size]) : '';
    const purchased = mapping.purchased ? parseNumericValue(r[mapping.purchased]) : 0;
    const rawSold = mapping.sold ? parseNumericValue(r[mapping.sold]) : 0;
    const rawFullPrice = mapping.soldFullPrice
      ? parseNumericValue(r[mapping.soldFullPrice])
      : rawSold;
    const sold = mapping.sold ? rawSold : rawFullPrice;
    const soldFullPrice = mapping.soldFullPrice ? rawFullPrice : sold;
    const stock = mapping.stock ? parseNumericValue(r[mapping.stock]) : 0;
    const retailPrice = mapping.retailPrice ? parseNumericValue(r[mapping.retailPrice]) : 0;
    const costPrice = mapping.costPrice ? parseNumericValue(r[mapping.costPrice]) : 0;
    const season = mapping.season ? cleanStr(r[mapping.season]) : '';
    const saleWeek = mapping.saleWeek ? parseNumericValue(r[mapping.saleWeek]) : 0;
    const store = mapping.store ? cleanStr(r[mapping.store]) : '';
    if (
      !category &&
      !modelFit &&
      !color &&
      !size &&
      purchased === 0 &&
      sold === 0 &&
      soldFullPrice === 0
    ) {
      continue;
    }
    out.push({
      category,
      modelFit,
      color,
      size,
      purchased,
      sold,
      soldFullPrice,
      stock,
      retailPrice: retailPrice > 0 ? retailPrice : undefined,
      costPrice: costPrice > 0 ? costPrice : undefined,
      season: season || undefined,
      saleWeek: saleWeek > 0 ? saleWeek : undefined,
      store: store || undefined,
    });
  }
  return out;
}

export function analyzeSizeCurve(
  orders: OrderRow[],
  refRows: RefRow[],
  specFilter: string,
  idealConfig: IdealCurveConfig = {preset: 'all', centralBoost: 0, tailTrim: 0},
  sellOutRows: SellOutRow[] = [],
  lang: PmLang = 'it',
): SizeCurveAnalysis {
  const refByKey = new Map<string, RefRow>();
  const refByStyle = new Map<string, RefRow>();
  for (const ref of refRows) {
    if (ref.key && !refByKey.has(ref.key)) refByKey.set(ref.key, ref);
    if (ref.styleNumber && !refByStyle.has(ref.styleNumber)) {
      refByStyle.set(ref.styleNumber, ref);
    }
  }

  const normalizedFilter = normalizeSpecKey(specFilter || 'all');
  const filterByAll = !normalizedFilter || normalizedFilter === 'all';

  let hasExplicitSizeData = false;
  const actualCounts: Record<CanonicalSize, number> = {
    '38': 0,
    '40': 0,
    '42': 0,
    '44': 0,
    '46': 0,
    '48': 0,
    '50': 0,
  };

  let totalUnits = 0;
  let totalValue = 0;

  for (const o of orders) {
    const ref = refByKey.get(o.key) ?? refByStyle.get(o.styleNumber);
    if (filterByAll) {
      if (isPureUnsizedAccessory(o, ref)) continue;
    } else {
      const itemSpecKey = normalizeSpecKey(resolveOrderSpecRaw(o, ref));
      if (itemSpecKey !== normalizedFilter) continue;
    }

    totalUnits += o.units;
    totalValue += o.value;

    if (o.sizeUnits && Object.keys(o.sizeUnits).length > 0) {
      let matchedAny = false;
      for (const [rawSize, qty] of Object.entries(o.sizeUnits)) {
        const shares = resolveSizeShares(rawSize);
        if (shares.length > 0) {
          for (const sh of shares) {
            actualCounts[sh.size] += qty * sh.weight;
          }
          matchedAny = true;
          hasExplicitSizeData = true;
        }
      }
      if (matchedAny) continue;
    }

    // Fallback when order file provides style-color totals without explicit size columns
    const cat = classifyPmCategory(o.category, o.subcategory, ref?.specifica ?? '');
    const baseDist = CATEGORY_DISTRIBUTIONS[cat === 'altro' ? 'all' : cat];
    let weightSum = 0;
    const weights = {} as Record<CanonicalSize, number>;
    for (const s of CANONICAL_SIZES) {
      const w = Math.max(0.5, baseDist[s]);
      weights[s] = w;
      weightSum += w;
    }
    for (const s of CANONICAL_SIZES) {
      actualCounts[s] += (o.units * weights[s]) / weightSum;
    }
  }

  const sellOutCounts: Record<CanonicalSize, number> = {
    '38': 0,
    '40': 0,
    '42': 0,
    '44': 0,
    '46': 0,
    '48': 0,
    '50': 0,
  };
  let totalSellOutDemand = 0;
  const exactSellOutMatches = filterByAll
    ? sellOutRows
    : sellOutRows.filter((r) => normalizeSpecKey(r.category) === normalizedFilter);
  const filterCatFallback = classifyPmCategory('', '', normalizedFilter);
  const effectiveSellOutRows = filterByAll
    ? sellOutRows
    : exactSellOutMatches.length > 0
      ? exactSellOutMatches
      : sellOutRows.filter(
          (r) => classifyPmCategory(r.category, '', '') === filterCatFallback,
        );

  for (const row of effectiveSellOutRows) {
    const cat = classifyPmCategory(row.category, '', '');
    if (filterByAll && cat === 'altro') continue;

    const shares = resolveSizeShares(row.size);
    if (shares.length === 0) continue;
    const sold = Math.max(0, row.sold);
    const stockoutMissed = row.stock <= 0 && sold > 0 ? sold * 0.25 : 0;
    const demand = sold + stockoutMissed;
    for (const sh of shares) {
      sellOutCounts[sh.size] += demand * sh.weight;
    }
    totalSellOutDemand += demand;
  }

  const hasSellOutBenchmark = totalSellOutDemand > 0;
  const idealCurve = buildIdealCurve(idealConfig);
  const actualSum = CANONICAL_SIZES.reduce((acc, s) => acc + actualCounts[s], 0);

  const rawSizeCounts = CANONICAL_SIZES.map((s) => actualCounts[s]);
  const targetRoundedTotal = Math.round(
    Math.abs(actualSum - totalUnits) < 0.01 ? totalUnits : actualSum,
  );
  const floored = rawSizeCounts.map((v) => Math.floor(v));
  let remainder = targetRoundedTotal - floored.reduce((a, b) => a + b, 0);
  if (remainder > 0) {
    const orderByFrac = rawSizeCounts
      .map((v, i) => ({idx: i, frac: v - floored[i]}))
      .sort((a, b) => b.frac - a.frac);
    for (let k = 0; k < orderByFrac.length && remainder > 0; k++) {
      floored[orderByFrac[k].idx] += 1;
      remainder -= 1;
    }
  } else if (remainder < 0) {
    const orderByFracAsc = rawSizeCounts
      .map((v, i) => ({idx: i, frac: v - floored[i]}))
      .sort((a, b) => a.frac - b.frac);
    for (let k = 0; k < orderByFracAsc.length && remainder < 0; k++) {
      if (floored[orderByFracAsc[k].idx] > 0) {
        floored[orderByFracAsc[k].idx] -= 1;
        remainder += 1;
      }
    }
  }

  const points: SizeCurvePoint[] = CANONICAL_SIZES.map((size, idx) => {
    const actualUnits = floored[idx];
    const actualPct = actualSum > 0 ? (actualCounts[size] / actualSum) * 100 : 0;
    const idealPct = idealCurve[size];
    const sellOutUnits = Math.round(sellOutCounts[size]);
    const sellOutPct = hasSellOutBenchmark
      ? (sellOutCounts[size] / totalSellOutDemand) * 100
      : null;
    const activeBenchmarkPct = sellOutPct ?? idealPct;
    return {
      size,
      sizeLabel: SIZE_DISPLAY_LABELS[size],
      actualUnits,
      actualPct: Number(actualPct.toFixed(1)),
      idealPct: Number(idealPct.toFixed(1)),
      sellOutUnits,
      sellOutPct: sellOutPct !== null ? Number(sellOutPct.toFixed(1)) : null,
      activeBenchmarkPct: Number(activeBenchmarkPct.toFixed(1)),
      deltaPct: Number((actualPct - activeBenchmarkPct).toFixed(1)),
    };
  });

  const pCore = points.find((p) => p.size === '46');
  const coreSizeActualPct = pCore?.actualPct ?? 0;
  const coreSizeBenchmarkPct = pCore?.activeBenchmarkPct ?? idealCurve['46'];
  const centralBandActualPct = Number(
    points
      .filter((p) => p.size === '44' || p.size === '46' || p.size === '48')
      .reduce((s, p) => s + p.actualPct, 0)
      .toFixed(1),
  );
  const centralBandBenchmarkPct = Number(
    points
      .filter((p) => p.size === '44' || p.size === '46' || p.size === '48')
      .reduce((s, p) => s + p.activeBenchmarkPct, 0)
      .toFixed(1),
  );

  const suggestedExtraOnCore =
    totalUnits > 0 && coreSizeBenchmarkPct > coreSizeActualPct
      ? Math.round(((coreSizeBenchmarkPct - coreSizeActualPct) / 100) * totalUnits)
      : 0;

  const alerts: SizeCurveAnalysis['alerts'] = [];
  if (totalUnits === 0) {
    alerts.push({
      severity: 'warning',
      title:
        lang === 'en'
          ? 'No garments in selected specification'
          : lang === 'ru'
            ? 'Нет позиций в выбранной спецификации'
            : 'Nessun capo nella specifica selezionata',
      detail:
        lang === 'en'
          ? 'Select another Specification in "Extra-Fine Luxury Ideal Curve" to view the size distribution.'
          : lang === 'ru'
            ? 'Выберите другую спецификацию в блоке «Идеальная кривая люкса Extra-Fine» для отображения размерной сетки.'
            : 'Seleziona un’altra Specifica in "Curva Ideale Lusso Extra-Fine" per visualizzare la distribuzione taglie.',
    });
  } else {
    const gapCore = coreSizeActualPct - coreSizeBenchmarkPct;
    const cStr = coreSizeActualPct.toFixed(1);
    const bStr = coreSizeBenchmarkPct.toFixed(1);
    if (gapCore <= -3) {
      alerts.push({
        severity: 'critical',
        title:
          lang === 'en'
            ? `Core size 46 (M) critically under-ordered (${cStr}% vs ${bStr}%)`
            : lang === 'ru'
              ? `Ключевой размер 46 (M) критически недозаказан (${cStr}% vs ${bStr}%)`
              : `Taglia centrale 46 (M) criticamente sottostimata (${cStr}% vs ${bStr}%)`,
        detail:
          lang === 'en'
            ? `Across scale 38/40 XS · 42/44 S · 46 M · 48 L · 50 XL, size 46 (M) is the anchor. Recommend adding +${suggestedExtraOnCore} pcs on size 46 (M).`
            : lang === 'ru'
              ? `В шкале 38/40 XS · 42/44 S · 46 M · 48 L · 50 XL размер 46 (M) является ядром. Рекомендуется добавить +${suggestedExtraOnCore} шт на размер 46 (M).`
              : `Nella scala 38/40 XS · 42/44 S · 46 M · 48 L · 50 XL la 46 (M) è il baricentro. Suggerito integrare +${suggestedExtraOnCore} pz sulla 46 (M).`,
      });
    } else if (gapCore <= -1.2) {
      alerts.push({
        severity: 'warning',
        title:
          lang === 'en'
            ? `Core size 46 (M) slightly below benchmark (${cStr}% vs ${bStr}%)`
            : lang === 'ru'
              ? `Ключевой размер 46 (M) немного ниже бенчмарка (${cStr}% vs ${bStr}%)`
              : `Taglia centrale 46 (M) leggermente sotto benchmark (${cStr}% vs ${bStr}%)`,
        detail:
          lang === 'en'
            ? `Add +${suggestedExtraOnCore} pcs on size 46 (M) to prevent broken sizes during the first weeks of sell-out.`
            : lang === 'ru'
              ? `Добавьте +${suggestedExtraOnCore} шт на размер 46 (M), чтобы избежать выбивания размеров в первые недели продаж.`
              : `Integrare +${suggestedExtraOnCore} pz sulla 46 (M) per prevenire rotture di stock nelle prime settimane di sell-out.`,
      });
    } else {
      alerts.push({
        severity: 'ok',
        title:
          lang === 'en'
            ? `Size 46 (M) coverage aligned (${cStr}% vs ${bStr}%)`
            : lang === 'ru'
              ? `Покрытие размера 46 (M) сбалансировано (${cStr}% vs ${bStr}%)`
              : `Presidio Taglia 46 (M) allineato (${cStr}% vs ${bStr}%)`,
        detail:
          lang === 'en'
            ? 'Core size 46 (M) respects the full scale 38–40 (XS) through 50 (XL).'
            : lang === 'ru'
              ? 'Базовый размер 46 (M) соответствует полной шкале от 38–40 (XS) до 50 (XL).'
              : 'La taglia baricentro 46 (M) rispetta la scala completa 38–40 (XS) fino a 50 (XL).',
      });
    }

    const wingsActual = points
      .filter((p) => p.size === '38' || p.size === '40' || p.size === '50')
      .reduce((s, p) => s + p.actualPct, 0);
    const wingsBenchmark = points
      .filter((p) => p.size === '38' || p.size === '40' || p.size === '50')
      .reduce((s, p) => s + p.activeBenchmarkPct, 0);
    if (wingsActual - wingsBenchmark > 3) {
      alerts.push({
        severity: 'warning',
        title:
          lang === 'en'
            ? `Excess on wings 38–40 (XS) / 50 (XL) (${wingsActual.toFixed(1)}% vs ${wingsBenchmark.toFixed(1)}%)`
            : lang === 'ru'
              ? `Переизбыток на крайних размерах 38–40 (XS) / 50 (XL) (${wingsActual.toFixed(1)}% vs ${wingsBenchmark.toFixed(1)}%)`
              : `Eccesso sulle ali 38–40 (XS) / 50 (XL) (${wingsActual.toFixed(1)}% vs ${wingsBenchmark.toFixed(1)}%)`,
        detail:
          lang === 'en'
            ? 'Shift budget from wing sizes to core sizes 44 (S) – 46 (M) – 48 (L) to improve full-price sell-through.'
            : lang === 'ru'
              ? 'Перераспределите бюджет с крайних размеров на центральные 44 (S) – 46 (M) – 48 (L) для роста продаж по полной цене.'
              : 'Spostare budget dalle taglie laterali verso le centrali 44 (S) – 46 (M) – 48 (L) migliora il sell-through a prezzo pieno.',
      });
    }
  }

  return {
    points,
    totalUnits,
    totalValue,
    hasExplicitSizeData,
    hasSellOutBenchmark,
    coreSizeActualPct,
    coreSizeBenchmarkPct,
    centralBandActualPct,
    centralBandBenchmarkPct,
    suggestedExtraOnCore,
    alerts,
  };
}

/**
 * Normalizes a JOOR Color Code string into its primary dominant color/material token:
 * 1. Strips numeric codes in parentheses, e.g. "(2421)", "(0986 0002)"
 * 2. Replaces "_" with spaces and lowercases
 * 3. Strips leading fantasy variant prefixes ("var fondo ", "var toni ", "var galles ", "var ")
 * 4. Extracts the first word (keeping multi-word "pasta tartarugata" intact for metal/accessory detection)
 */
export function normalizeColor(raw: string): string {
  let s = raw
    .replace(/\([^)]*\)/g, ' ')
    .replace(/_/g, ' ')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();

  // Strip leading fantasy variant prefixes (ordered longest first)
  s = s.replace(/^(?:var\s+fondo|var\s+toni|var\s+galles|var)\s+/, '').trim();
  if (!s) return '';

  if (s.startsWith('pasta tartarugata')) {
    return 'pasta tartarugata';
  }
  const rawFirstWord = (s.split(' ')[0] ?? '').replace(/^['’]+|['’]+$/g, '');
  if (!rawFirstWord) return '';
  if (rawFirstWord.includes('/') || rawFirstWord.includes('-')) {
    const firstPart = rawFirstWord
      .split(/[/\-]+/)
      .find((part) => part.trim().length > 0);
    return (firstPart ?? rawFirstWord).replace(/^['’]+|['’]+$/g, '');
  }
  return rawFirstWord;
}

const BLOCCO_9_METALS = new Set(['oro', 'nickel', 'platino', 'pasta tartarugata']);
const BLOCCO_1_NERI = new Set(['nero', 'neropanna', 'fumo', 'charcoal', 'black']);
const BLOCCO_2_BLU = new Set(['blu', 'avio', 'celeste']);
const BLOCCO_3_GRIGI = new Set(['grigio', 'stone', 'opale']);
const BLOCCO_4_CAMMELLI = new Set([
  'beige',
  'cammello',
  'panna',
  'bianco',
  'crema',
  'caramello',
  'cappuccino',
  'champagne',
  'margarina',
  'tortora',
  'camel',
  'ivory',
]);
const BLOCCO_5_MARRONI = new Set([
  'marrone',
  'fango',
  'marmotta',
  'tabacco',
  'gianduia',
  'caffe',
  'caffè',
  'cioccolato',
  'cacao',
  'cuoio',
  'fondente',
  'bronzo',
  'tortuga',
  'cognac',
  'espresso',
]);
const BLOCCO_6_VERDI = new Set(['verde', 'muschio', 'oliva']);
const BLOCCO_7_ROSSI = new Set([
  'bordeaux',
  'prugna',
  'susina',
  'ruggine',
  'rosa',
  'cipria',
  'arancio',
  'rosso',
]);
const BLOCCO_8_GIALLI = new Set(['senape', 'giallo', 'pesca', 'geometrico']);

export function classifyColorMacroBlock(rawColor: string): MacroBlockId {
  const primary = normalizeColor(rawColor);
  if (!primary) return 'unclassified';

  // Rule evaluation in exact blueprint order:
  // Blocco 9 (Accessori & Metalli) evaluated first
  if (BLOCCO_9_METALS.has(primary)) return 'blocco9';
  if (BLOCCO_1_NERI.has(primary)) return 'blocco1';
  if (BLOCCO_2_BLU.has(primary)) return 'blocco2';
  if (BLOCCO_3_GRIGI.has(primary)) return 'blocco3';
  if (BLOCCO_4_CAMMELLI.has(primary)) return 'blocco4';
  if (BLOCCO_5_MARRONI.has(primary)) return 'blocco5';
  if (BLOCCO_6_VERDI.has(primary)) return 'blocco6';
  if (BLOCCO_7_ROSSI.has(primary)) return 'blocco7';
  if (BLOCCO_8_GIALLI.has(primary)) return 'blocco8';
  return 'unclassified';
}

export function resolveColorSwatchHex(
  rawColor: string,
  macroBlockId: MacroBlockId,
): string {
  const full = rawColor
    .replace(/\([^)]*\)/g, ' ')
    .replace(/_/g, ' ')
    .toLowerCase();
  const primary = normalizeColor(rawColor);

  // Neri & Antracite
  if (primary === 'nero' || primary === 'neropanna' || primary === 'black') {
    return '#111111';
  }
  if (primary === 'fumo' || primary === 'charcoal') return '#374151';

  // Blu & Celesti
  if (full.includes('blu notte') || full.includes('blu dark')) return '#172554';
  if (full.includes('blu chiaro') || primary === 'celeste') return '#38BDF8';
  if (primary === 'avio') return '#3B6E9C';
  if (full.includes('blu denim')) return '#2563EB';
  if (primary === 'blu') return '#1D4ED8';

  // Grigi & Stone
  if (primary === 'grigio') return '#7A7F87';
  if (primary === 'stone') return '#A8A29E';
  if (primary === 'opale') return '#CBD5E1';

  // Cammelli, Beige & Panna
  if (primary === 'bianco' || primary === 'panna' || primary === 'ivory') {
    return '#EFECE6';
  }
  if (primary === 'crema' || primary === 'champagne' || primary === 'margarina') {
    return '#E8DEC8';
  }
  if (primary === 'beige') return '#D6C2A5';
  if (primary === 'cammello' || primary === 'camel') return '#C6975E';
  if (primary === 'caramello' || primary === 'cappuccino') return '#B07D56';
  if (primary === 'tortora') return '#9B8B7A';

  // Marroni & Terre
  if (
    primary === 'cioccolato' ||
    primary === 'cacao' ||
    primary === 'fondente' ||
    primary === 'espresso'
  ) {
    return '#4A2816';
  }
  if (primary === 'marrone' || primary === 'caffe' || primary === 'caffè') {
    return '#6E4327';
  }
  if (primary === 'fango' || primary === 'marmotta') return '#6E5B4B';
  if (
    primary === 'tabacco' ||
    primary === 'cuoio' ||
    primary === 'cognac' ||
    primary === 'tortuga'
  ) {
    return '#8C4E27';
  }
  if (primary === 'bronzo') return '#8C6239';

  // Verdi & Muschio
  if (primary === 'verde') return '#15803D';
  if (primary === 'muschio') return '#2E5A36';
  if (primary === 'oliva') return '#5C6F2B';

  // Rossi, Bordeaux & Prugna
  if (primary === 'bordeaux') return '#7F1D1D';
  if (primary === 'prugna' || primary === 'susina') return '#581C4C';
  if (primary === 'rosso') return '#DC2626';
  if (primary === 'ruggine' || primary === 'arancio') return '#C2410C';
  if (primary === 'rosa' || primary === 'cipria') return '#DB7093';

  // Gialli, Senape & Fantasie
  if (primary === 'giallo') return '#EAB308';
  if (primary === 'senape') return '#CA8A04';
  if (primary === 'pesca') return '#FB923C';
  if (primary === 'geometrico') return '#B45309';

  // Metalli
  if (primary === 'oro') return '#D4AF37';
  if (primary === 'nickel') return '#94A3B8';
  if (primary === 'platino') return '#CBD5E1';
  if (primary === 'pasta tartarugata') return '#78350F';

  return MACRO_BLOCK_BY_ID.get(macroBlockId)?.swatchHex ?? '#B68D4C';
}

export function guessColorClassification(
  colorName: string,
  _colorCode = '',
): PmColorClass | 'metal' | 'unclassified' {
  const blockId = classifyColorMacroBlock(colorName);
  return MACRO_BLOCK_BY_ID.get(blockId)?.defaultClass ?? 'unclassified';
}

export function analyzeColorMatrix(
  orders: OrderRow[],
  refRows: RefRow[],
  colorOverrides: Record<string, PmColorClass>,
  sellOutRows: SellOutRow[] = [],
  lang: PmLang = 'it',
): ColorMatrixAnalysis {
  const blockLabels = PM_MACRO_BLOCK_LABELS[lang];
  const catLabels = PM_CATEGORY_LABELS[lang];
  const refByKey = new Map<string, RefRow>();
  const colorCodeToName = new Map<string, string>();
  const addColorCodeEntry = (rawCode: string, label: string) => {
    const cleanLbl = label.trim();
    if (!rawCode || !cleanLbl || /^\d+$/.test(cleanLbl)) return;
    const digitsOnly = rawCode.replace(/\D/g, '');
    if (digitsOnly) {
      const noZero = digitsOnly.replace(/^0+/, '');
      if (noZero && !colorCodeToName.has(noZero)) colorCodeToName.set(noZero, cleanLbl);
      if (digitsOnly.length >= 10) {
        const prefix4 = digitsOnly.padStart(12, '0').slice(0, 4);
        if (!colorCodeToName.has(prefix4)) colorCodeToName.set(prefix4, cleanLbl);
      } else if (digitsOnly.length <= 4) {
        const pad4 = digitsOnly.padStart(4, '0');
        if (!colorCodeToName.has(pad4)) colorCodeToName.set(pad4, cleanLbl);
      }
    }
  };
  for (const ref of refRows) {
    if (ref.key && !refByKey.has(ref.key)) refByKey.set(ref.key, ref);
    if (ref.colorCode) {
      addColorCodeEntry(ref.rawColorCode || ref.colorCode, ref.colorCode);
    }
  }
  for (const o of orders) {
    if (o.colorCode && o.colorName) {
      addColorCodeEntry(o.colorCode, o.colorName);
    }
  }

  // Sell-out aggregation by normalized raw color, primary token, and Macro-Block color
  const sellOutByExact = new Map<string, {purchased: number; sold: number}>();
  const sellOutByPrimary = new Map<string, {purchased: number; sold: number}>();
  const sellOutByMacroBlock = new Map<
    MacroBlockId,
    {purchased: number; soldFullPrice: number}
  >();

  for (const row of sellOutRows) {
    const rawColor = row.color.trim();
    const resolvedColor = resolveLuisaColorCode(rawColor, colorCodeToName);
    const purchased = Math.max(0, row.purchased);
    const soldFP = Math.max(0, row.soldFullPrice ?? row.sold);

    if (resolvedColor) {
      const token = resolvedColor.toLowerCase();
      const prev = sellOutByExact.get(token) ?? {purchased: 0, sold: 0};
      prev.purchased += purchased;
      prev.sold += soldFP;
      sellOutByExact.set(token, prev);

      const primary = normalizeColor(resolvedColor);
      if (primary) {
        const pPrev = sellOutByPrimary.get(primary) ?? {purchased: 0, sold: 0};
        pPrev.purchased += purchased;
        pPrev.sold += soldFP;
        sellOutByPrimary.set(primary, pPrev);
      }
    }

    if (purchased > 0 || soldFP > 0) {
      const blockId = classifyColorMacroBlock(resolvedColor);
      const bPrev = sellOutByMacroBlock.get(blockId) ?? {
        purchased: 0,
        soldFullPrice: 0,
      };
      bPrev.purchased += purchased;
      bPrev.soldFullPrice += soldFP;
      sellOutByMacroBlock.set(blockId, bPrev);
    }
  }

  const colorGroups = new Map<
    string,
    {
      id: string;
      colorName: string;
      normalizedPrimary: string;
      colorCode: string;
      macroBlockId: MacroBlockId;
      skus: Set<string>;
      units: number;
      value: number;
    }
  >();

  let totalBudget = 0;
  let totalUnits = 0;

  for (const o of orders) {
    const refColor = refByKey.get(o.key)?.colorCode ?? '';
    const colorName = (
      o.colorName ||
      refColor ||
      o.colorCode ||
      'Altro'
    ).trim();
    const colorCode = o.colorCode || refByKey.get(o.key)?.rawColorCode || '';
    const id = colorName.toLowerCase();
    const normalizedPrimary = normalizeColor(colorName);
    const macroBlockId = classifyColorMacroBlock(colorName);

    const entry = colorGroups.get(id) ?? {
      id,
      colorName,
      normalizedPrimary,
      colorCode,
      macroBlockId,
      skus: new Set<string>(),
      units: 0,
      value: 0,
    };
    entry.skus.add(o.key || `${o.styleName}|${colorName}`);
    entry.units += o.units;
    entry.value += o.value;
    totalBudget += o.value;
    totalUnits += o.units;
    colorGroups.set(id, entry);
  }

  let carryOverBudget = 0;
  let carryOverUnits = 0;
  let fashionBudget = 0;
  let fashionUnits = 0;
  let metalBudget = 0;
  let metalUnits = 0;
  const metalSkus = new Set<string>();
  let metalColorCount = 0;
  let unclassifiedBudget = 0;
  let unclassifiedUnits = 0;
  const unclassifiedSkus = new Set<string>();
  let unclassifiedColorCount = 0;

  const provisional = [...colorGroups.values()].map((g) => {
    const blockMeta = MACRO_BLOCK_BY_ID.get(g.macroBlockId)!;
    const isAutoUnclassified = g.macroBlockId === 'unclassified';
    const override = colorOverrides[g.id];
    const classification: PmColorClass | 'metal' | 'unclassified' =
      g.macroBlockId === 'blocco9'
        ? override ?? 'metal'
        : override ?? blockMeta.defaultClass;

    if (classification === 'carryover') {
      carryOverBudget += g.value;
      carryOverUnits += g.units;
    } else if (classification === 'fashion') {
      fashionBudget += g.value;
      fashionUnits += g.units;
    } else if (classification === 'metal') {
      metalBudget += g.value;
      metalUnits += g.units;
      g.skus.forEach((s) => metalSkus.add(s));
      metalColorCount++;
    } else {
      unclassifiedBudget += g.value;
      unclassifiedUnits += g.units;
      g.skus.forEach((s) => unclassifiedSkus.add(s));
      unclassifiedColorCount++;
    }

    return {
      ...g,
      blockMeta,
      classification,
      isAutoUnclassified,
      isOverridden: override !== undefined,
    };
  });

  // Blocco 9 (Accessori & Metalli) is excluded from textile Carry-Over / Fashion %
  const textileBudget = carryOverBudget + fashionBudget;
  const textileUnits = carryOverUnits + fashionUnits;

  const entries: ColorMatrixEntry[] = provisional
    .map((g) => {
      const denom =
        g.classification === 'carryover' || g.classification === 'fashion'
          ? textileBudget
          : totalBudget;
      const budgetSharePct = denom > 0 ? (g.value / denom) * 100 : 0;

      let soMatch = sellOutByExact.get(g.id);
      if (!soMatch && g.normalizedPrimary) {
        soMatch = sellOutByPrimary.get(g.normalizedPrimary);
      }
      if (!soMatch && sellOutByExact.size > 0) {
        for (const [k, v] of sellOutByExact) {
          if (k.includes(g.id) || g.id.includes(k)) {
            soMatch = v;
            break;
          }
        }
      }
      const sellThroughPct =
        soMatch && soMatch.purchased > 0
          ? Number(((soMatch.sold / soMatch.purchased) * 100).toFixed(1))
          : undefined;
      const lowCoverageAlert =
        sellThroughPct !== undefined && sellThroughPct >= 70 && budgetSharePct < 4;

      return {
        id: g.id,
        colorName: g.colorName,
        normalizedPrimary: g.normalizedPrimary || '—',
        colorCode: g.colorCode || '—',
        macroBlockId: g.macroBlockId,
        macroBlockOrder: g.blockMeta.order,
        macroBlockTitle: blockLabels[g.macroBlockId]?.title ?? g.blockMeta.title,
        macroBlockShortTitle:
          blockLabels[g.macroBlockId]?.shortTitle ?? g.blockMeta.shortTitle,
        swatchHex: resolveColorSwatchHex(g.colorName, g.macroBlockId),
        clusterSwatchHex: g.blockMeta.swatchHex,
        classification: g.classification,
        isAutoUnclassified: g.isAutoUnclassified,
        isOverridden: g.isOverridden,
        skuCount: g.skus.size,
        units: g.units,
        value: g.value,
        budgetSharePct: Number(budgetSharePct.toFixed(1)),
        sellOutPurchased: soMatch?.purchased,
        sellOutSold: soMatch?.sold,
        sellThroughPct: sellThroughPct,
        lowCoverageAlert,
      };
    })
    .sort((a, b) => b.value - a.value);

  const clusteredEntries = [...entries].sort((a, b) => {
    if (a.macroBlockOrder !== b.macroBlockOrder) {
      return a.macroBlockOrder - b.macroBlockOrder;
    }
    return b.value - a.value;
  });

  // Build Macro-Blocks aggregate summaries (Blocchi 1..8, Altro if present, Blocco 9)
  const blockEntryMap = new Map<MacroBlockId, ColorMatrixEntry[]>();
  for (const e of entries) {
    const arr = blockEntryMap.get(e.macroBlockId) ?? [];
    arr.push(e);
    blockEntryMap.set(e.macroBlockId, arr);
  }

  const macroBlocks: MacroBlockSummary[] = MACRO_BLOCKS.filter((meta) => {
    const list = blockEntryMap.get(meta.id) ?? [];
    const so = sellOutByMacroBlock.get(meta.id);
    const hasSo = Boolean(so && (so.purchased > 0 || so.soldFullPrice > 0));
    // Always show the 8 core textile macro-blocks and Blocco 9/Unclassified if populated in order or sell-out
    if (meta.id === 'unclassified') return list.length > 0 || hasSo;
    if (meta.id === 'blocco9') return list.length > 0 || hasSo;
    return true;
  }).map((meta) => {
    const list = blockEntryMap.get(meta.id) ?? [];
    const units = list.reduce((s, e) => s + e.units, 0);
    const value = list.reduce((s, e) => s + e.value, 0);
    const skuCount = list.reduce((s, e) => s + e.skuCount, 0);
    let bCarryBudget = 0;
    let bFashionBudget = 0;
    let bCarryUnits = 0;
    let bFashionUnits = 0;
    let hasCarry = false;
    let hasFashion = false;
    let hasMetal = false;
    let hasUnclassified = false;

    for (const e of list) {
      if (e.classification === 'carryover') {
        bCarryBudget += e.value;
        bCarryUnits += e.units;
        hasCarry = true;
      } else if (e.classification === 'fashion') {
        bFashionBudget += e.value;
        bFashionUnits += e.units;
        hasFashion = true;
      } else if (e.classification === 'metal') {
        hasMetal = true;
      } else {
        hasUnclassified = true;
      }
    }

    let classificationState: MacroBlockSummary['classificationState'];
    if (list.length === 0) {
      classificationState = meta.defaultClass;
    } else if (hasCarry && hasFashion) {
      classificationState = 'mixed';
    } else if (hasCarry) {
      classificationState = 'carryover';
    } else if (hasFashion) {
      classificationState = 'fashion';
    } else if (hasMetal) {
      classificationState = 'metal';
    } else if (hasUnclassified) {
      classificationState = 'unclassified';
    } else {
      classificationState = meta.defaultClass;
    }

    const budgetSharePct =
      meta.id === 'blocco9'
        ? totalBudget > 0
          ? Number(((value / totalBudget) * 100).toFixed(1))
          : 0
        : textileBudget > 0
          ? Number((((bCarryBudget + bFashionBudget) / textileBudget) * 100).toFixed(1))
          : 0;

    const bSo = sellOutByMacroBlock.get(meta.id) ?? {
      purchased: 0,
      soldFullPrice: 0,
    };
    const sellOutFullPricePct =
      bSo.purchased > 0
        ? Number(((bSo.soldFullPrice / bSo.purchased) * 100).toFixed(1))
        : null;

    return {
      id: meta.id,
      order: meta.order,
      code: meta.code,
      title: blockLabels[meta.id]?.title ?? meta.title,
      shortTitle: blockLabels[meta.id]?.shortTitle ?? meta.shortTitle,
      swatchHex: meta.swatchHex,
      defaultClass: meta.defaultClass,
      isMetalBlock: meta.id === 'blocco9',
      isUnclassifiedBlock: meta.id === 'unclassified',
      classificationState,
      skuCount,
      colorCount: list.length,
      units,
      value,
      budgetSharePct,
      carryOverBudget: bCarryBudget,
      fashionBudget: bFashionBudget,
      carryOverUnits: bCarryUnits,
      fashionUnits: bFashionUnits,
      sellOutPurchased: bSo.purchased,
      sellOutSoldFullPrice: bSo.soldFullPrice,
      sellOutFullPricePct,
      entries: list,
    };
  });

  const carryOverPct = textileBudget > 0 ? (carryOverBudget / textileBudget) * 100 : 0;
  const fashionPct = textileBudget > 0 ? (fashionBudget / textileBudget) * 100 : 0;
  const cPctStr = carryOverPct.toFixed(1);
  const fPctStr = fashionPct.toFixed(1);

  let status: 'green' | 'yellow' | 'red' = 'green';
  let label =
    lang === 'en'
      ? 'GREEN · Optimal Luxury Balance'
      : lang === 'ru'
        ? 'ЗЕЛЁНЫЙ · Оптимальный баланс люкс'
        : 'VERDE · Equilibrio Lusso Ottimale';
  let summary =
    lang === 'en'
      ? `Standard at ${cPctStr}% (target 60–70%) and Fashion at ${fPctStr}% (target 30–40%) of textile budget.`
      : lang === 'ru'
        ? `Standard составляет ${cPctStr}% (цель 60–70%), Fashion — ${fPctStr}% (цель 30–40%) от текстильного бюджета.`
        : `Standard al ${cPctStr}% (target 60–70%) e Fashion al ${fPctStr}% (target 30–40%) sul budget tessile.`;

  if (textileBudget === 0) {
    status = 'yellow';
    label =
      lang === 'en'
        ? 'AWAITING DATA · No Textile Garments'
        : lang === 'ru'
          ? 'ОЖИДАНИЕ ДАННЫХ · Нет текстильных позиций'
          : 'ATTESA DATI · Nessun Capo Tessile';
    summary =
      lang === 'en'
        ? 'Upload an FW27 order to evaluate the textile color matrix.'
        : lang === 'ru'
          ? 'Загрузите заказ FW27 для оценки цветовой матрицы.'
          : 'Carica un ordine FW27 per valutare la matrice colore tessile.';
  } else if (fashionPct > 45 || carryOverPct < 55) {
    status = 'red';
    label =
      lang === 'en'
        ? 'RED · Fashion Over-Exposure Risk'
        : lang === 'ru'
          ? 'КРАСНЫЙ · Риск перегруза Fashion'
          : 'ROSSO · Rischio Sforamento Fashion';
    summary =
      lang === 'en'
        ? `Fashion at ${fPctStr}% (> 40%) and Standard at ${cPctStr}% (< 60%). High end-of-season markdown risk.`
        : lang === 'ru'
          ? `Fashion на уровне ${fPctStr}% (> 40%) и Standard на уровне ${cPctStr}% (< 60%). Риск нераспроданных остатков.`
          : `Fashion al ${fPctStr}% (> 40%) e Standard al ${cPctStr}% (< 60%). Rischio invenduto a fine stagione.`;
  } else if (fashionPct > 40 || carryOverPct < 60) {
    status = 'yellow';
    label =
      lang === 'en'
        ? 'AMBER · Fashion Ceiling Exceeded'
        : lang === 'ru'
          ? 'ЖЁЛТЫЙ · Превышен порог Fashion'
          : 'GIALLO · Soglia Fashion Superata';
    summary =
      lang === 'en'
        ? `Warning: Fashion colors (${fPctStr}%) exceed the 40% ceiling or Standard colors drop below 60%.`
        : lang === 'ru'
          ? `Внимание: доля Fashion (${fPctStr}%) превышает лимит 40% или Standard опускается ниже 60%.`
          : `Attenzione: i colori Fashion (${fPctStr}%) superano il tetto del 40% o i colori Standard scendono sotto il 60%.`;
  } else if (carryOverPct > 75) {
    status = 'yellow';
    label =
      lang === 'en'
        ? 'AMBER · Overly Conservative Mix'
        : lang === 'ru'
          ? 'ЖЁЛТЫЙ · Слишком консервативный микс'
          : 'GIALLO · Eccesso Conservativo';
    summary =
      lang === 'en'
        ? `Standard at ${cPctStr}% (> 70%): very safe collection but risks lower window desirability.`
        : lang === 'ru'
          ? `Standard составляет ${cPctStr}% (> 70%): безопасная закупка, но снижается визуальная выразительность витрины.`
          : `Standard al ${cPctStr}% (> 70%): collezione molto sicura ma con rischio di minore desiderabilità vetrina.`;
  }

  const stackedByBlock = macroBlocks
    .filter((b) => !b.isMetalBlock && (b.carryOverBudget > 0 || b.fashionBudget > 0))
    .map((b) => ({
      blockId: b.id,
      group: b.shortTitle,
      swatchHex: b.swatchHex,
      carryOverBudget: b.carryOverBudget,
      fashionBudget: b.fashionBudget,
      carryOverUnits: b.carryOverUnits,
      fashionUnits: b.fashionUnits,
      sellOutPurchased: b.sellOutPurchased,
      sellOutSoldFullPrice: b.sellOutSoldFullPrice,
      sellOutFullPricePct: b.sellOutFullPricePct,
    }));

  const sellOutByBlock = macroBlocks
    .filter(
      (b) =>
        b.sellOutPurchased > 0 ||
        b.sellOutSoldFullPrice > 0 ||
        (!b.isMetalBlock && (b.carryOverBudget > 0 || b.fashionBudget > 0)),
    )
    .map((b) => ({
      blockId: b.id,
      group: b.shortTitle,
      title: b.title,
      swatchHex: b.swatchHex,
      purchased: b.sellOutPurchased,
      soldFullPrice: b.sellOutSoldFullPrice,
      sellOutPct: b.sellOutFullPricePct ?? 0,
    }));

  const totalSellOutPurchased = sellOutByBlock.reduce((s, b) => s + b.purchased, 0);
  const totalSellOutSoldFullPrice = sellOutByBlock.reduce(
    (s, b) => s + b.soldFullPrice,
    0,
  );
  const hasSellOutData = totalSellOutPurchased > 0 || totalSellOutSoldFullPrice > 0;
  const totalSellOutFullPricePct =
    totalSellOutPurchased > 0
      ? Number(((totalSellOutSoldFullPrice / totalSellOutPurchased) * 100).toFixed(1))
      : null;

  // Stacked breakdown by Category (excluding metal-classified rows from textile totals)
  const groupMap = new Map<
    string,
    {
      group: string;
      carryOverBudget: number;
      fashionBudget: number;
      carryOverUnits: number;
      fashionUnits: number;
    }
  >();

  const entryClassById = new Map<string, PmColorClass | 'metal' | 'unclassified'>();
  for (const e of entries) {
    entryClassById.set(e.id, e.classification);
  }

  for (const o of orders) {
    const refColor = refByKey.get(o.key)?.colorCode ?? '';
    const colorName = (o.colorName || refColor || o.colorCode || 'Altro').trim();
    const cls = entryClassById.get(colorName.toLowerCase());
    if (cls !== 'carryover' && cls !== 'fashion') continue;

    const cat = classifyPmCategory(
      o.category,
      o.subcategory,
      refByKey.get(o.key)?.specifica ?? '',
    );
    const groupLabel = catLabels[cat];
    const g = groupMap.get(groupLabel) ?? {
      group: groupLabel,
      carryOverBudget: 0,
      fashionBudget: 0,
      carryOverUnits: 0,
      fashionUnits: 0,
    };
    if (cls === 'carryover') {
      g.carryOverBudget += o.value;
      g.carryOverUnits += o.units;
    } else {
      g.fashionBudget += o.value;
      g.fashionUnits += o.units;
    }
    groupMap.set(groupLabel, g);
  }

  return {
    entries,
    macroBlocks,
    metalSummary: {
      units: metalUnits,
      value: metalBudget,
      skuCount: metalSkus.size,
      colorCount: metalColorCount,
    },
    unclassifiedSummary: {
      units: unclassifiedUnits,
      value: unclassifiedBudget,
      skuCount: unclassifiedSkus.size,
      colorCount: unclassifiedColorCount,
    },
    totalBudget,
    textileBudget,
    totalUnits,
    textileUnits,
    carryOverBudget,
    carryOverUnits,
    carryOverPct: Number(carryOverPct.toFixed(1)),
    fashionBudget,
    fashionUnits,
    fashionPct: Number(fashionPct.toFixed(1)),
    trafficLight: {status, label, summary},
    stackedByBlock,
    sellOutByBlock,
    hasSellOutData,
    totalSellOutPurchased,
    totalSellOutSoldFullPrice,
    totalSellOutFullPricePct,
    stackedByGroup: [...groupMap.values()].sort(
      (a, b) =>
        b.carryOverBudget + b.fashionBudget - (a.carryOverBudget + a.fashionBudget),
    ),
    clusteredEntries,
  };
}

export function analyzeDepthAndAssortment(
  orders: OrderRow[],
  refRows: RefRow[],
  analysis: CollectionAnalysis,
  sellOutRows: SellOutRow[] = [],
  lang: PmLang = 'it',
): DepthAssortmentAnalysis {
  const refByKey = new Map<string, RefRow>();
  const refByStyle = new Map<string, RefRow>();
  for (const ref of refRows) {
    if (ref.key && !refByKey.has(ref.key)) refByKey.set(ref.key, ref);
    if (ref.styleNumber && !refByStyle.has(ref.styleNumber)) {
      refByStyle.set(ref.styleNumber, ref);
    }
  }

  const sellOutByModel = new Map<string, {purchased: number; sold: number}>();
  for (const row of sellOutRows) {
    const key = row.modelFit.trim().toLowerCase();
    if (!key) continue;
    const prev = sellOutByModel.get(key) ?? {purchased: 0, sold: 0};
    prev.purchased += Math.max(0, row.purchased);
    prev.sold += Math.max(0, row.sold);
    sellOutByModel.set(key, prev);
  }

  const hasSellOutIconics = sellOutByModel.size > 0;

  const skuMap = new Map<
    string,
    {
      skuKey: string;
      styleName: string;
      styleNumber: string;
      colorName: string;
      colorDigits: string;
      altColorCode: string;
      categoryLabel: string;
      image: string;
      gr: string;
      units: number;
      value: number;
      size46Raw: number;
      size48Raw: number;
      explicitSizesSet: Set<string>;
      hasExplicit: boolean;
      cat: ClassifiedPmCategory;
    }
  >();

  const variantsByStyle = new Map<string, Set<string>>();

  for (const o of orders) {
    const ref = refByKey.get(o.key) ?? refByStyle.get(o.styleNumber);
    const styleName = o.styleName || ref?.model || o.styleNumber || 'SKU';
    const colorName = o.colorName || ref?.colorCode || o.colorCode || 'Unico';
    const skuKey = `${(o.styleNumber || styleName).toLowerCase()}||${colorName.toLowerCase()}`;
    const styleGroupKey = (o.styleNumber || styleName).toLowerCase();

    const vSet = variantsByStyle.get(styleGroupKey) ?? new Set<string>();
    vSet.add(colorName.toLowerCase());
    variantsByStyle.set(styleGroupKey, vSet);

    const cat = classifyPmCategory(o.category, o.subcategory, ref?.specifica ?? '');
    const gr = ref?.gr ?? '—';
    const truthImg = resolveTruthItemPhoto({
      styleNumber: o.styleNumber || o.rawStyleNumber,
      colorDigits: o.colorCode,
      altColorCode: o.altColorCode,
      key: o.key,
      styleName,
    });
    const bestImg = truthImg || ref?.photo || o.image || '';

    const item = skuMap.get(skuKey) ?? {
      skuKey,
      styleName,
      styleNumber: o.styleNumber || o.rawStyleNumber || '—',
      colorName,
      colorDigits: o.colorCode,
      altColorCode: o.altColorCode ?? '',
      categoryLabel: ref?.specifica || o.subcategory || o.category || 'Apparel',
      image: bestImg,
      gr,
      units: 0,
      value: 0,
      size46Raw: 0,
      size48Raw: 0,
      explicitSizesSet: new Set<string>(),
      hasExplicit: false,
      cat,
    };

    item.units += o.units;
    item.value += o.value;
    if (!item.image && bestImg) item.image = bestImg;

    if (o.sizeUnits && Object.keys(o.sizeUnits).length > 0) {
      let local46 = 0;
      let local48 = 0;
      let rowHadExplicit = false;
      for (const [rawS, qty] of Object.entries(o.sizeUnits)) {
        if (qty <= 0) continue;
        const shares = resolveSizeShares(rawS);
        if (shares.length > 0) {
          rowHadExplicit = true;
          for (const sh of shares) {
            item.explicitSizesSet.add(sh.size);
            if (sh.size === '46') local46 += qty * sh.weight;
            if (sh.size === '48') local48 += qty * sh.weight;
          }
        }
      }
      if (rowHadExplicit) {
        item.hasExplicit = true;
        item.size46Raw += local46;
        item.size48Raw += local48;
      }
    }

    skuMap.set(skuKey, item);
  }

  const rawList = [...skuMap.values()].map((item) => {
    const coreSizes =
      item.cat === 'altro'
        ? 1
        : item.hasExplicit
          ? Math.max(1, item.explicitSizesSet.size)
          : 7;
    const dist = CATEGORY_DISTRIBUTIONS[item.cat === 'altro' ? 'all' : item.cat];
    const size46Qty = item.hasExplicit
      ? item.size46Raw
      : (item.units * dist['46']) / 100;
    const size48Qty = item.hasExplicit
      ? item.size48Raw
      : (item.units * dist['48']) / 100;
    const avgDepthPerSize = item.units / coreSizes;
    const centralQtyAvg = item.cat === 'altro' ? item.units : (size46Qty + size48Qty) / 2;

    const risk: PmRiskLevel =
      item.cat === 'altro'
        ? item.units < 3
          ? 'high'
          : item.units < 6
            ? 'medium'
            : 'low'
        : centralQtyAvg < 2 || avgDepthPerSize < 1.8
          ? 'high'
          : centralQtyAvg < 3 || avgDepthPerSize < 2.8
            ? 'medium'
            : 'low';

    let soStats = sellOutByModel.get(item.styleName.toLowerCase());
    if (!soStats && sellOutByModel.size > 0) {
      for (const [k, v] of sellOutByModel) {
        if (item.styleName.toLowerCase().includes(k) || k.includes(item.styleName.toLowerCase())) {
          soStats = v;
          break;
        }
      }
    }
    const sellThroughPct =
      soStats && soStats.purchased > 0
        ? Number(((soStats.sold / soStats.purchased) * 100).toFixed(1))
        : undefined;

    const styleGroupKey = (item.styleNumber !== '—' ? item.styleNumber : item.styleName).toLowerCase();
    const optionVariants = variantsByStyle.get(styleGroupKey)?.size ?? 1;

    return {
      ...item,
      optionVariants,
      avgDepthPerSize: Number(avgDepthPerSize.toFixed(1)),
      size46Qty: Number(size46Qty.toFixed(1)),
      size48Qty: Number(size48Qty.toFixed(1)),
      centralQtyAvg: Number(centralQtyAvg.toFixed(1)),
      risk,
      sellThroughPct,
    };
  });

  const rankedForIconic = [...rawList].sort((a, b) => {
    if (hasSellOutIconics) {
      const stA = a.sellThroughPct ?? -1;
      const stB = b.sellThroughPct ?? -1;
      if (stA !== stB) return stB - stA;
    }
    return b.value - a.value;
  });
  const iconicThresholdCount = Math.max(1, Math.ceil(rankedForIconic.length * 0.25));
  const iconicKeys = new Set(
    rankedForIconic.slice(0, iconicThresholdCount).map((s) => s.skuKey),
  );

  const skus: SkuDepthItem[] = rawList
    .map((item) => {
      const isIconic =
        iconicKeys.has(item.skuKey) ||
        (item.sellThroughPct !== undefined && item.sellThroughPct >= 75);
      const recommendation =
        item.risk === 'high'
          ? item.optionVariants > 1
            ? lang === 'en'
              ? `Consolidate color variants (${item.optionVariants} colors) and shift to Best Seller`
              : lang === 'ru'
                ? `Сократить палитру (${item.optionVariants} цв.) и перенести в хит продаж`
                : `Consolidare varianti (${item.optionVariants} col.) e spostare su Best Seller`
            : lang === 'en'
              ? 'Reinforce core sizes 46 (M) – 48 (L) (+4 pcs min)'
              : lang === 'ru'
                ? 'Усилить центральные размеры 46 (M) – 48 (L) (мин. +4 шт)'
                : 'Rinforzare taglie centrali 46 (M) – 48 (L) (+4 pz min)'
          : item.risk === 'medium'
            ? lang === 'en'
              ? 'Borderline on 46 (M) / 48 (L): monitor closely in pre-order'
              : lang === 'ru'
                ? 'На грани по 46 (M) / 48 (L): контролировать в предзаказе'
                : 'Al limite su 46 (M) / 48 (L): monitorare in fase di pre-ordine'
            : isIconic
              ? lang === 'en'
                ? 'Iconic Style well protected across core sizes'
                : lang === 'ru'
                  ? 'Культовая модель надёжно покрыта по базовым размерам'
                  : 'Capo Iconico ben presidiato sulle taglie chiave'
              : lang === 'en'
                ? 'Adequate size depth'
                : lang === 'ru'
                  ? 'Достаточная глубина'
                  : 'Profondità adeguata';

      return {
        skuKey: item.skuKey,
        styleName: item.styleName,
        styleNumber: item.styleNumber,
        colorName: item.colorName,
        categoryLabel: item.categoryLabel,
        image: item.image,
        gr: item.gr,
        units: item.units,
        value: item.value,
        optionVariants: item.optionVariants,
        avgDepthPerSize: item.avgDepthPerSize,
        size46Qty: item.size46Qty,
        size48Qty: item.size48Qty,
        centralQtyAvg: item.centralQtyAvg,
        risk: item.risk,
        isIconic,
        sellThroughPct: item.sellThroughPct,
        recommendation,
      };
    })
    .sort((a, b) => {
      const rankRisk = {high: 0, medium: 1, low: 2};
      return rankRisk[a.risk] - rankRisk[b.risk] || b.value - a.value;
    });

  const totalUnits = skus.reduce((s, x) => s + x.units, 0);
  const totalValue = skus.reduce((s, x) => s + x.value, 0);
  const highRisk = skus.filter((s) => s.risk === 'high');
  const highRiskVal = highRisk.reduce((s, x) => s + x.value, 0);

  return {
    skus,
    totalSkus: skus.length,
    totalStyles: analysis.looks.length || variantsByStyle.size,
    totalUnits,
    totalValue,
    avgDepthGlobal:
      skus.length > 0
        ? Number((skus.reduce((s, x) => s + x.avgDepthPerSize, 0) / skus.length).toFixed(1))
        : 0,
    highRiskCount: highRisk.length,
    mediumRiskCount: skus.filter((s) => s.risk === 'medium').length,
    lowRiskCount: skus.filter((s) => s.risk === 'low').length,
    iconicCount: skus.filter((s) => s.isIconic).length,
    highRiskValueSharePct:
      totalValue > 0 ? Number(((highRiskVal / totalValue) * 100).toFixed(1)) : 0,
    hasSellOutIconics,
  };
}

export function simulateLongTailReallocation(
  depth: DepthAssortmentAnalysis,
  cutPercent: number,
): WhatIfSimulationResult {
  const nonIconicTail = [...depth.skus]
    .filter((s) => !s.isIconic)
    .sort((a, b) => a.units - b.units || a.value - b.value);

  const targetCutCount =
    cutPercent <= 0
      ? 0
      : Math.min(
          nonIconicTail.length,
          Math.round((depth.totalSkus * cutPercent) / 100),
        );

  const cutSkus = nonIconicTail.slice(0, targetCutCount);
  const freedBudget = cutSkus.reduce((s, x) => s + x.value, 0);
  const freedUnits = cutSkus.reduce((s, x) => s + x.units, 0);

  const iconics = depth.skus
    .filter((s) => s.isIconic)
    .sort((a, b) => (b.sellThroughPct ?? b.value) - (a.sellThroughPct ?? a.value));

  const iconicWeightTotal =
    iconics.reduce((s, x) => s + Math.max(1, x.value), 0) || 1;

  const boostedIconics = iconics.map((ic) => {
    const share = Math.max(1, ic.value) / iconicWeightTotal;
    const addedBudget = freedBudget * share;
    const avgUnitPrice = ic.units > 0 ? ic.value / ic.units : 350;
    const addedUnits = Math.round(addedBudget / Math.max(50, avgUnitPrice));
    const afterUnits = ic.units + addedUnits;
    const extraCentral = addedUnits * 0.55;
    const sizesCount =
      ic.avgDepthPerSize > 0 && ic.units > 0
        ? Math.max(1, Math.round(ic.units / ic.avgDepthPerSize))
        : 7;
    return {
      skuKey: ic.skuKey,
      styleName: ic.styleName,
      colorName: ic.colorName,
      beforeUnits: ic.units,
      addedUnits,
      afterUnits,
      addedBudget,
      afterCentralDepth: Number((ic.centralQtyAvg + extraCentral / 2).toFixed(1)),
      sizesCount,
    };
  });

  const beforeAvgDepthIconic =
    iconics.length > 0
      ? Number((iconics.reduce((s, x) => s + x.avgDepthPerSize, 0) / iconics.length).toFixed(1))
      : 0;
  const afterAvgDepthIconic =
    boostedIconics.length > 0
      ? Number(
          (
            boostedIconics.reduce((s, x) => s + x.afterUnits / x.sizesCount, 0) /
            boostedIconics.length
          ).toFixed(1),
        )
      : beforeAvgDepthIconic;

  const cutSet = new Set(cutSkus.map((s) => s.skuKey));
  const boostedHighRiskSaved = iconics.filter((ic, idx) => {
    if (ic.risk !== 'high') return false;
    const boosted = boostedIconics[idx];
    if (!boosted) return false;
    const isSingleUnitCategory =
      boosted.sizesCount === 1 &&
      ic.centralQtyAvg === ic.units &&
      Math.abs(ic.avgDepthPerSize - ic.units) < 0.05;
    if (isSingleUnitCategory) {
      return boosted.afterUnits >= 3;
    }
    const afterAvgDepth = boosted.afterUnits / Math.max(1, boosted.sizesCount);
    return boosted.afterCentralDepth >= 2 && afterAvgDepth >= 1.8;
  }).length;

  const afterHighRiskCount = Math.max(
    0,
    depth.skus.filter((s) => !cutSet.has(s.skuKey) && s.risk === 'high').length -
      boostedHighRiskSaved,
  );

  return {
    cutPercent,
    skusCutCount: cutSkus.length,
    skusRemainingCount: depth.totalSkus - cutSkus.length,
    freedBudget,
    freedUnits,
    beforeAvgDepthIconic,
    afterAvgDepthIconic,
    beforeHighRiskCount: depth.highRiskCount,
    afterHighRiskCount,
    cutSkus,
    boostedIconics,
  };
}

export type TopBottomStatus = 'optimal' | 'top_heavy' | 'bottom_heavy' | 'missing';

export interface MacroMixSummary {
  macro: MacroAnalisiCategory | 'ALTRO';
  label: string;
  orderSkus: number;
  orderSkuPct: number;
  orderStyles: number;
  orderUnits: number;
  orderUnitsPct: number;
  orderValue: number;
  orderValuePct: number;
  avgUnitsPerSku: number;
  catalogSkus: number;
  catalogSharePct: number;
  assortmentCoveragePct: number;
  skuShareDeltaPp: number;
  sellOutPurchased: number;
  sellOutFullPriceSold: number;
  sellOutFullPricePct: number;
}

export interface SubgroupMixItem {
  sottogruppo: string;
  macroAnalisi: MacroAnalisiCategory | 'ALTRO';
  orderSkus: number;
  orderUnits: number;
  orderValue: number;
  catalogSkus: number;
  shareInsideMacroPct: number;
  catalogShareInsideMacroPct: number;
  coveragePct: number;
}

export interface TopBottomSkuItem {
  skuKey: string;
  styleNumber: string;
  styleName: string;
  colorName: string;
  colorDigits: string;
  macroAnalisi: MacroAnalisiCategory | 'ALTRO';
  sottogruppo: string;
  image: string;
  gr: string;
  units: number;
  value: number;
  catalogMatched: boolean;
}

export interface TopBottomCatalogSuggestion {
  joorStyleId: string;
  styleNumber: string;
  styleName: string;
  colorDigits: string;
  colorLabel: string;
  macroAnalisi: MacroAnalisiCategory;
  sottogruppo: string;
  image: string;
  gr: string;
  grList: string[];
  completesLooks: string[];
  inLooks: string[];
  alreadyOrdered: boolean;
  orderedUnits: number;
  garderobeCompleteness: number;
}

export interface TopBottomOrderedLookItem {
  model: string;
  colorCode: string;
  styleNumber: string;
  photo: string;
  matched: boolean;
  units: number;
  value: number;
  specifica: string;
  macroAnalisi?: string;
  order: number;
}

export interface TopBottomOrderedLookThumb {
  look: string;
  gr: string;
  fotolook: string;
  completeness: number;
  apparelMatched: number;
  apparelTotal: number;
  units: number;
  value: number;
  isPartial: boolean;
  isOrdered: boolean;
  items: TopBottomOrderedLookItem[];
  missingLabels: string[];
}

export interface TopBottomGarderobeProposal {
  joorStyleId: string;
  styleNumber: string;
  styleName: string;
  colorDigits: string;
  colorLabel: string;
  macroAnalisi: MacroAnalisiCategory;
  sottogruppo: string;
  image: string;
  gr: string;
  completesLooks: string[];
  inLooks: string[];
  alreadyOrdered: boolean;
  orderedUnits: number;
}

export interface TopBottomOrderedGarderobeBlock {
  gr: string;
  completeness: number;
  completeLooks: number;
  orderedLooksCount: number;
  totalLooks: number;
  units: number;
  value: number;
  orderedLooks: TopBottomOrderedLookThumb[];
  proposals: TopBottomGarderobeProposal[];
}

export interface TopBottomRebalanceCalc {
  addTarget: 'BOTTOM' | 'TOP' | 'NONE';
  targetRatio: number;
  currentRatio: number | null;
  exactTargetCount: number;
  xExact: number;
  ceilAdd: number;
  ceilNewTotal: number;
  ceilNewRatio: number | null;
  ceilDeltaFromTarget: number | null;
  roundAdd: number;
  roundNewTotal: number;
  roundNewRatio: number | null;
  roundDeltaFromTarget: number | null;
  isOutsideCorridor: boolean;
}

export interface TopBottomRatioAnalysis {
  orderTopSkus: number;
  orderBottomSkus: number;
  orderTopBottomSkuRatio: number | null;
  targetRatioSku: number;
  targetRatioDisplay: number;
  catalogTopSkus: number;
  catalogBottomSkus: number;
  catalogTotalSkus: number;
  deltaRatio: number | null;
  deviationPct: number | null;
  topStylesCount: number;
  bottomStylesCount: number;
  styleRatio: number | null;
  topUnits: number;
  bottomUnits: number;
  unitsRatio: number | null;
  topValue: number;
  bottomValue: number;
  valueRatio: number | null;
  totalOrderedSkus: number;
  totalOrderedUnits: number;
  totalOrderedValue: number;
  status: TopBottomStatus;
  statusBadge: string;
  diagnosisTitle: string;
  diagnosisDetail: string;
  idealBottomForCurrentTop: number;
  bottomSkusDelta: number;
  idealTopForCurrentBottom: number;
  topSkusDelta: number;
  rebalanceCalc: TopBottomRebalanceCalc;
  primaryActionText: string;
  macroBreakdown: MacroMixSummary[];
  subgroups: SubgroupMixItem[];
  topSubgroups: SubgroupMixItem[];
  bottomSubgroups: SubgroupMixItem[];
  orderedSkus: TopBottomSkuItem[];
  recommendedCatalogSkus: TopBottomCatalogSuggestion[];
  recommendedGarderobeBlocks?: TopBottomOrderedGarderobeBlock[];
  orderedGarderobeBlocks: TopBottomOrderedGarderobeBlock[];
  recommendedPriorityMacro: 'BOTTOM' | 'TOP' | 'BALANCED';
  hasSellOutData: boolean;
  totalSellOutPurchased: number;
  totalSellOutFullPriceSold: number;
  totalSellOutFullPricePct: number;
}

const MACRO_DISPLAY_LABELS: Record<
  PmLang,
  Record<MacroAnalisiCategory | 'ALTRO', string>
> = {
  it: {
    TOP: 'TOP',
    BOTTOM: 'BOTTOM',
    'ABITI/TUTE': 'ABITI / TUTE',
    OUTERWEAR: 'OUTERWEAR',
    ACCESSORI: 'ACCESSORI',
    CALZATURE: 'CALZATURE',
    ALTRO: 'ALTRO / NON CLASS.',
  },
  en: {
    TOP: 'TOP',
    BOTTOM: 'BOTTOM',
    'ABITI/TUTE': 'DRESSES / JUMPSUITS',
    OUTERWEAR: 'OUTERWEAR',
    ACCESSORI: 'ACCESSORIES',
    CALZATURE: 'FOOTWEAR',
    ALTRO: 'OTHER / UNCLASSIFIED',
  },
  ru: {
    TOP: 'TOP (Верх)',
    BOTTOM: 'BOTTOM (Низ)',
    'ABITI/TUTE': 'ПЛАТЬЯ / КОМБ.',
    OUTERWEAR: 'ВЕРХНЯЯ ОДЕЖДА',
    ACCESSORI: 'АКСЕССУАРЫ',
    CALZATURE: 'ОБУВЬ',
    ALTRO: 'ПРОЧЕЕ',
  },
};

function normalizeDigitsToken(raw: string): string {
  return raw.replace(/\D/g, '').replace(/^0+/, '');
}

function stripTrailingEightZeros(digits: string): string {
  return digits.length > 8 && digits.endsWith('00000000')
    ? digits.slice(0, -8)
    : digits;
}

function buildCatalogSubgroupCounts(): Map<string, number> {
  const counts = new Map<string, number>();
  for (const entry of MACRO_ANALISI_CATALOG) {
    const key = `${entry.macroAnalisi}||${entry.sottogruppo || entry.macroAnalisi}`;
    counts.set(key, (counts.get(key) ?? 0) + 1);
  }
  // Align duplicate row 22606867 (Mano I, Maglieria) so subgroup sum within TOP = 130
  const maglieriaKey = 'TOP||Maglieria';
  counts.set(maglieriaKey, (counts.get(maglieriaKey) ?? 0) + 1);
  return counts;
}

const CATALOG_SUBGROUP_COUNTS = buildCatalogSubgroupCounts();

export function analyzeTopBottomRatio(
  orders: OrderRow[],
  refRows: RefRow[],
  lang: PmLang = 'it',
  collectionAnalysis?: CollectionAnalysis,
  sellOutRows: SellOutRow[] = [],
): TopBottomRatioAnalysis {
  const refByKey = new Map<string, RefRow>();
  const refByStyle = new Map<string, RefRow>();
  const refByModelName = new Map<string, RefRow>();
  for (const ref of refRows) {
    if (ref.key && !refByKey.has(ref.key)) refByKey.set(ref.key, ref);
    if (ref.styleNumber && !refByStyle.has(ref.styleNumber)) {
      refByStyle.set(ref.styleNumber, ref);
    }
    const normModel = ref.model.trim().toLowerCase().replace(/\s+/g, ' ');
    if (normModel && !refByModelName.has(normModel)) {
      refByModelName.set(normModel, ref);
    }
  }

  const skuMap = new Map<
    string,
    TopBottomSkuItem & {styleGroupKey: string}
  >();
  const orderedCatalogSkuKeys = new Set<string>();
  const orderedRefKeys = new Set<string>();
  const orderedStyleNumbers = new Set<string>();

  for (const o of orders) {
    if (o.units <= 0 && o.value <= 0) continue;
    const ref = refByKey.get(o.key) ?? refByStyle.get(o.styleNumber);
    if (o.key) orderedRefKeys.add(o.key);
    if (ref?.key) orderedRefKeys.add(ref.key);
    const styleName = o.styleName || ref?.model || o.styleNumber || 'SKU';
    const colorName = o.colorName || ref?.colorCode || o.colorCode || 'Unico';
    const styleId = (o.styleNumber || styleName).trim().toLowerCase();
    const skuKey = `${styleId}||${colorName.trim().toLowerCase()}`;

    const resolved = resolveMacroAnalisi({
      explicitMacro: o.macroAnalisi || ref?.macroAnalisi,
      explicitSub: o.sottogruppo || ref?.sottogruppo,
      styleNumber: o.styleNumber || ref?.styleNumber,
      rawStyleNumber: o.rawStyleNumber,
      colorDigits: o.colorCode || ref?.rawColorCode,
      altColorCode: o.altColorCode,
      key: o.key || ref?.key,
      styleName,
      specifica: ref?.specifica,
      category: o.category,
      subcategory: o.subcategory,
      isAccessory: ref?.isAccessory,
    });

    const normMacro = normalizeMacroAnalisiValue(resolved.macroAnalisi);
    const macroAnalisi: MacroAnalisiCategory | 'ALTRO' =
      MACRO_ANALISI_ORDER.includes(normMacro as MacroAnalisiCategory)
        ? (normMacro as MacroAnalisiCategory)
        : 'ALTRO';
    const sottogruppo =
      resolved.sottogruppo ||
      (macroAnalisi === 'ALTRO' ? 'Altro' : macroAnalisi);

    const styleNumClean = normalizeDigitsToken(
      o.styleNumber || o.rawStyleNumber || ref?.styleNumber || '',
    );
    const colorDigitsClean = stripTrailingEightZeros(
      normalizeDigitsToken(
        o.colorCode || o.altColorCode || ref?.rawColorCode || '',
      ),
    );
    if (styleNumClean) {
      orderedStyleNumbers.add(styleNumClean);
      if (colorDigitsClean) {
        orderedCatalogSkuKeys.add(`${styleNumClean}|${colorDigitsClean}`);
        if (colorDigitsClean.length <= 4) {
          orderedCatalogSkuKeys.add(`${styleNumClean}|${colorDigitsClean}00000000`);
        }
      }
    }

    const truthImg = resolveTruthItemPhoto({
      styleNumber: o.styleNumber || o.rawStyleNumber,
      colorDigits: o.colorCode,
      altColorCode: o.altColorCode,
      key: o.key,
      styleName,
    });
    const bestImg = truthImg || ref?.photo || o.image || '';

    const existing = skuMap.get(skuKey);
    if (existing) {
      existing.units += o.units;
      existing.value += o.value;
      if (!existing.image && bestImg) existing.image = bestImg;
      if (!existing.catalogMatched && resolved.catalogMatched) {
        existing.catalogMatched = true;
      }
    } else {
      skuMap.set(skuKey, {
        skuKey,
        styleGroupKey: styleId,
        styleNumber: o.styleNumber || o.rawStyleNumber || ref?.styleNumber || '—',
        styleName,
        colorName,
        colorDigits: o.colorCode || ref?.rawColorCode || '',
        macroAnalisi,
        sottogruppo,
        image: bestImg,
        gr: ref?.gr ?? '—',
        units: o.units,
        value: o.value,
        catalogMatched: resolved.catalogMatched,
      });
    }
  }

  const orderedSkus: TopBottomSkuItem[] = [...skuMap.values()]
    .map(({styleGroupKey: _sg, ...rest}) => rest)
    .sort((a, b) => b.value - a.value || b.units - a.units);

  const macroBuckets = new Map<
    MacroAnalisiCategory | 'ALTRO',
    {skus: number; styles: Set<string>; units: number; value: number}
  >();
  for (const cat of MACRO_ANALISI_ORDER) {
    macroBuckets.set(cat, {skus: 0, styles: new Set(), units: 0, value: 0});
  }

  const subgroupOrderBuckets = new Map<
    string,
    {
      macroAnalisi: MacroAnalisiCategory | 'ALTRO';
      sottogruppo: string;
      orderSkus: number;
      orderUnits: number;
      orderValue: number;
    }
  >();

  for (const sku of [...skuMap.values()]) {
    const mBucket = macroBuckets.get(sku.macroAnalisi) ?? {
      skus: 0,
      styles: new Set<string>(),
      units: 0,
      value: 0,
    };
    mBucket.skus += 1;
    mBucket.styles.add(sku.styleGroupKey);
    mBucket.units += sku.units;
    mBucket.value += sku.value;
    macroBuckets.set(sku.macroAnalisi, mBucket);

    const sgKey = `${sku.macroAnalisi}||${sku.sottogruppo}`;
    const sgBucket = subgroupOrderBuckets.get(sgKey) ?? {
      macroAnalisi: sku.macroAnalisi,
      sottogruppo: sku.sottogruppo,
      orderSkus: 0,
      orderUnits: 0,
      orderValue: 0,
    };
    sgBucket.orderSkus += 1;
    sgBucket.orderUnits += sku.units;
    sgBucket.orderValue += sku.value;
    subgroupOrderBuckets.set(sgKey, sgBucket);
  }

  const totalOrderedSkus = orderedSkus.length;
  const totalOrderedUnits = orderedSkus.reduce((s, x) => s + x.units, 0);
  const totalOrderedValue = orderedSkus.reduce((s, x) => s + x.value, 0);
  const catalogTotalSkus = CATALOG_BENCHMARK_COUNTS.total;

  const sellOutByMacro = new Map<
    MacroAnalisiCategory | 'ALTRO',
    {purchased: number; soldFullPrice: number}
  >();
  for (const cat of MACRO_ANALISI_ORDER) {
    sellOutByMacro.set(cat, {purchased: 0, soldFullPrice: 0});
  }
  const orderByModelName = new Map<string, OrderRow>();
  const orderByStyle = new Map<string, OrderRow>();
  for (const o of orders) {
    if (o.styleNumber && !orderByStyle.has(o.styleNumber)) {
      orderByStyle.set(o.styleNumber, o);
    }
    const nm = o.styleName.trim().toLowerCase().replace(/\s+/g, ' ');
    if (nm && !orderByModelName.has(nm)) {
      orderByModelName.set(nm, o);
    }
  }

  for (const so of sellOutRows) {
    const purchased = Math.max(0, so.purchased);
    const soldFP = Math.max(0, so.soldFullPrice ?? so.sold);
    if (purchased <= 0 && soldFP <= 0) continue;

    const directMacro = normalizeMacroAnalisiValue(so.category);
    let resolvedCat: MacroAnalisiCategory | 'ALTRO' = MACRO_ANALISI_ORDER.includes(
      directMacro as MacroAnalisiCategory,
    )
      ? (directMacro as MacroAnalisiCategory)
      : 'ALTRO';

    if (resolvedCat === 'ALTRO') {
      const mfTrim = so.modelFit.trim();
      const mfDigits = normalizeDigitsToken(mfTrim);
      const mfLower = mfTrim.toLowerCase().replace(/\s+/g, ' ');
      const refMatch =
        (mfDigits ? refByStyle.get(mfDigits) : undefined) ??
        (mfLower ? refByModelName.get(mfLower) : undefined);
      const ordMatch =
        (mfDigits ? orderByStyle.get(mfDigits) : undefined) ??
        (mfLower ? orderByModelName.get(mfLower) : undefined);

      const resolved = resolveMacroAnalisi({
        explicitMacro: refMatch?.macroAnalisi || ordMatch?.macroAnalisi,
        styleNumber: mfDigits || refMatch?.styleNumber || ordMatch?.styleNumber,
        styleName: mfTrim || refMatch?.model || ordMatch?.styleName,
        specifica: refMatch?.specifica || so.category,
        category: so.category || ordMatch?.category,
        subcategory: ordMatch?.subcategory,
        colorDigits: so.color,
        isAccessory: refMatch?.isAccessory,
      });
      const normM = normalizeMacroAnalisiValue(resolved.macroAnalisi);
      if (MACRO_ANALISI_ORDER.includes(normM as MacroAnalisiCategory)) {
        resolvedCat = normM as MacroAnalisiCategory;
      }
    }

    const prev = sellOutByMacro.get(resolvedCat) ?? {purchased: 0, soldFullPrice: 0};
    prev.purchased += purchased;
    prev.soldFullPrice += soldFP;
    sellOutByMacro.set(resolvedCat, prev);
  }

  const macroKeys: Array<MacroAnalisiCategory | 'ALTRO'> = [
    ...MACRO_ANALISI_ORDER,
    ...(macroBuckets.has('ALTRO') || sellOutByMacro.has('ALTRO')
      ? (['ALTRO'] as const)
      : []),
  ];

  const macroBreakdown: MacroMixSummary[] = macroKeys.map((macro) => {
    const b = macroBuckets.get(macro) ?? {
      skus: 0,
      styles: new Set(),
      units: 0,
      value: 0,
    };
    const catCount =
      macro === 'ALTRO' ? 0 : (CATALOG_BENCHMARK_COUNTS[macro] ?? 0);
    const orderSkuPct =
      totalOrderedSkus > 0 ? (b.skus / totalOrderedSkus) * 100 : 0;
    const orderUnitsPct =
      totalOrderedUnits > 0 ? (b.units / totalOrderedUnits) * 100 : 0;
    const orderValuePct =
      totalOrderedValue > 0 ? (b.value / totalOrderedValue) * 100 : 0;
    const catalogSharePct =
      catalogTotalSkus > 0 ? (catCount / catalogTotalSkus) * 100 : 0;
    const assortmentCoveragePct =
      catCount > 0 ? (b.skus / catCount) * 100 : 0;
    const soBucket = sellOutByMacro.get(macro) ?? {
      purchased: 0,
      soldFullPrice: 0,
    };
    const sellOutFullPricePct =
      soBucket.purchased > 0
        ? Number(((soBucket.soldFullPrice / soBucket.purchased) * 100).toFixed(1))
        : 0;

    return {
      macro,
      label: MACRO_DISPLAY_LABELS[lang][macro],
      orderSkus: b.skus,
      orderSkuPct: Number(orderSkuPct.toFixed(1)),
      orderStyles: b.styles.size,
      orderUnits: b.units,
      orderUnitsPct: Number(orderUnitsPct.toFixed(1)),
      orderValue: b.value,
      orderValuePct: Number(orderValuePct.toFixed(1)),
      avgUnitsPerSku: b.skus > 0 ? Number((b.units / b.skus).toFixed(1)) : 0,
      catalogSkus: catCount,
      catalogSharePct: Number(catalogSharePct.toFixed(1)),
      assortmentCoveragePct: Number(assortmentCoveragePct.toFixed(1)),
      skuShareDeltaPp: Number((orderSkuPct - catalogSharePct).toFixed(1)),
      sellOutPurchased: soBucket.purchased,
      sellOutFullPriceSold: soBucket.soldFullPrice,
      sellOutFullPricePct,
    };
  });

  const totalSellOutPurchased = macroBreakdown.reduce(
    (s, m) => s + m.sellOutPurchased,
    0,
  );
  const totalSellOutFullPriceSold = macroBreakdown.reduce(
    (s, m) => s + m.sellOutFullPriceSold,
    0,
  );
  const hasSellOutData =
    totalSellOutPurchased > 0 || totalSellOutFullPriceSold > 0;
  const totalSellOutFullPricePct =
    totalSellOutPurchased > 0
      ? Number(((totalSellOutFullPriceSold / totalSellOutPurchased) * 100).toFixed(1))
      : 0;

  // Merge catalog subgroups & ordered subgroups
  const allSubgroupKeys = new Set<string>([
    ...CATALOG_SUBGROUP_COUNTS.keys(),
    ...subgroupOrderBuckets.keys(),
  ]);

  const subgroups: SubgroupMixItem[] = [...allSubgroupKeys]
    .map((key) => {
      const [macroRaw, subName] = key.split('||');
      const macroAnalisi = macroRaw as MacroAnalisiCategory | 'ALTRO';
      const ord = subgroupOrderBuckets.get(key);
      const orderSkus = ord?.orderSkus ?? 0;
      const orderUnits = ord?.orderUnits ?? 0;
      const orderValue = ord?.orderValue ?? 0;
      const catalogSkus = CATALOG_SUBGROUP_COUNTS.get(key) ?? 0;
      const macroOrdTotal = macroBuckets.get(macroAnalisi)?.skus ?? 0;
      const macroCatTotal =
        macroAnalisi === 'ALTRO'
          ? 0
          : (CATALOG_BENCHMARK_COUNTS[macroAnalisi] ?? 0);

      return {
        sottogruppo: subName,
        macroAnalisi,
        orderSkus,
        orderUnits,
        orderValue,
        catalogSkus,
        shareInsideMacroPct:
          macroOrdTotal > 0
            ? Number(((orderSkus / macroOrdTotal) * 100).toFixed(1))
            : 0,
        catalogShareInsideMacroPct:
          macroCatTotal > 0
            ? Number(((catalogSkus / macroCatTotal) * 100).toFixed(1))
            : 0,
        coveragePct:
          catalogSkus > 0
            ? Number(((orderSkus / catalogSkus) * 100).toFixed(1))
            : 0,
      };
    })
    .sort(
      (a, b) =>
        b.orderSkus - a.orderSkus ||
        b.catalogSkus - a.catalogSkus ||
        a.sottogruppo.localeCompare(b.sottogruppo),
    );

  const topSubgroups = subgroups.filter((s) => s.macroAnalisi === 'TOP');
  const bottomSubgroups = subgroups.filter((s) => s.macroAnalisi === 'BOTTOM');

  const topData = macroBuckets.get('TOP')!;
  const bottomData = macroBuckets.get('BOTTOM')!;
  const orderTopSkus = topData.skus;
  const orderBottomSkus = bottomData.skus;
  const topStylesCount = topData.styles.size;
  const bottomStylesCount = bottomData.styles.size;
  const topUnits = topData.units;
  const bottomUnits = bottomData.units;
  const topValue = topData.value;
  const bottomValue = bottomData.value;

  const orderTopBottomSkuRatio =
    orderBottomSkus > 0
      ? Number((orderTopSkus / orderBottomSkus).toFixed(2))
      : null;
  const styleRatio =
    bottomStylesCount > 0
      ? Number((topStylesCount / bottomStylesCount).toFixed(2))
      : null;
  const unitsRatio =
    bottomUnits > 0 ? Number((topUnits / bottomUnits).toFixed(2)) : null;
  const valueRatio =
    bottomValue > 0 ? Number((topValue / bottomValue).toFixed(2)) : null;

  const targetRatioDisplay = RECOMMENDED_TOP_BOTTOM_RATIO_TARGET; // 1.57
  const targetRatioSku = RECOMMENDED_TOP_BOTTOM_RATIO_TARGET;
  const rawRatioCurrent =
    orderBottomSkus > 0 ? orderTopSkus / orderBottomSkus : null;
  const deltaRatio =
    rawRatioCurrent !== null
      ? Number((rawRatioCurrent - targetRatioDisplay).toFixed(2))
      : null;
  const deviationPct =
    rawRatioCurrent !== null
      ? Number(
          (
            ((rawRatioCurrent - targetRatioDisplay) / targetRatioDisplay) *
            100
          ).toFixed(1),
        )
      : null;

  let status: TopBottomStatus = 'optimal';
  if (orderTopSkus === 0 && orderBottomSkus === 0) {
    status = 'missing';
  } else if (orderBottomSkus === 0 && orderTopSkus > 0) {
    status = 'top_heavy';
  } else if (orderTopSkus === 0 && orderBottomSkus > 0) {
    status = 'bottom_heavy';
  } else {
    const rawRatio = orderTopSkus / orderBottomSkus;
    if (rawRatio > targetRatioDisplay * 1.05) {
      status = 'top_heavy';
    } else if (rawRatio < targetRatioDisplay * 0.95) {
      status = 'bottom_heavy';
    } else {
      status = 'optimal';
    }
  }

  // Strictly additive formula against target = 1.57:
  // If ratio > 1.57 (or bottom === 0): add BOTTOM SKUs -> x = (top / 1.57) - bottom
  // If ratio < 1.57 (or top === 0): add TOP SKUs -> x = (bottom * 1.57) - top
  let addTarget: 'BOTTOM' | 'TOP' | 'NONE' = 'NONE';
  if (orderTopSkus === 0 && orderBottomSkus === 0) {
    addTarget = 'NONE';
  } else if (orderBottomSkus === 0 && orderTopSkus > 0) {
    addTarget = 'BOTTOM';
  } else if (orderTopSkus === 0 && orderBottomSkus > 0) {
    addTarget = 'TOP';
  } else if (rawRatioCurrent !== null) {
    if (Math.abs(rawRatioCurrent - targetRatioDisplay) < 0.005) {
      addTarget = 'NONE';
    } else if (rawRatioCurrent > targetRatioDisplay) {
      addTarget = 'BOTTOM';
    } else {
      addTarget = 'TOP';
    }
  }

  let exactTargetCount = 0;
  let xExact = 0;
  let ceilAdd = 0;
  let ceilNewTotal = 0;
  let ceilNewRatio: number | null = rawRatioCurrent;
  let ceilDeltaFromTarget: number | null = deltaRatio;
  let roundAdd = 0;
  let roundNewTotal = 0;
  let roundNewRatio: number | null = rawRatioCurrent;
  let roundDeltaFromTarget: number | null = deltaRatio;

  if (addTarget === 'BOTTOM') {
    exactTargetCount = orderTopSkus / targetRatioDisplay;
    xExact = Math.max(0, exactTargetCount - orderBottomSkus);
    ceilAdd = Math.max(1, Math.ceil(xExact));
    ceilNewTotal = orderBottomSkus + ceilAdd;
    ceilNewRatio = Number((orderTopSkus / ceilNewTotal).toFixed(2));
    ceilDeltaFromTarget = Number((orderTopSkus / ceilNewTotal - targetRatioDisplay).toFixed(2));
    roundAdd = Math.max(0, Math.round(xExact));
    roundNewTotal = orderBottomSkus + roundAdd;
    roundNewRatio =
      roundNewTotal > 0 ? Number((orderTopSkus / roundNewTotal).toFixed(2)) : null;
    roundDeltaFromTarget =
      roundNewTotal > 0
        ? Number((orderTopSkus / roundNewTotal - targetRatioDisplay).toFixed(2))
        : null;
  } else if (addTarget === 'TOP') {
    exactTargetCount = orderBottomSkus * targetRatioDisplay;
    xExact = Math.max(0, exactTargetCount - orderTopSkus);
    ceilAdd = Math.max(1, Math.ceil(xExact));
    ceilNewTotal = orderTopSkus + ceilAdd;
    ceilNewRatio =
      orderBottomSkus > 0
        ? Number((ceilNewTotal / orderBottomSkus).toFixed(2))
        : null;
    ceilDeltaFromTarget =
      orderBottomSkus > 0
        ? Number((ceilNewTotal / orderBottomSkus - targetRatioDisplay).toFixed(2))
        : null;
    roundAdd = Math.max(0, Math.round(xExact));
    roundNewTotal = orderTopSkus + roundAdd;
    roundNewRatio =
      orderBottomSkus > 0
        ? Number((roundNewTotal / orderBottomSkus).toFixed(2))
        : null;
    roundDeltaFromTarget =
      orderBottomSkus > 0
        ? Number((roundNewTotal / orderBottomSkus - targetRatioDisplay).toFixed(2))
        : null;
  }

  const rebalanceCalc: TopBottomRebalanceCalc = {
    addTarget,
    targetRatio: targetRatioDisplay,
    currentRatio: orderTopBottomSkuRatio,
    exactTargetCount: Number(exactTargetCount.toFixed(2)),
    xExact: Number(xExact.toFixed(2)),
    ceilAdd,
    ceilNewTotal,
    ceilNewRatio,
    ceilDeltaFromTarget,
    roundAdd,
    roundNewTotal,
    roundNewRatio,
    roundDeltaFromTarget,
    isOutsideCorridor: status === 'top_heavy' || status === 'bottom_heavy',
  };

  // Additive-only targets (never suggest trimming/removing SKUs)
  const idealBottomForCurrentTop =
    orderTopSkus > 0
      ? Math.max(orderBottomSkus, Math.ceil(orderTopSkus / targetRatioDisplay))
      : orderBottomSkus;
  const bottomSkusDelta = Math.max(0, idealBottomForCurrentTop - orderBottomSkus);
  const idealTopForCurrentBottom =
    orderBottomSkus > 0
      ? Math.max(orderTopSkus, Math.ceil(orderBottomSkus * targetRatioDisplay))
      : orderTopSkus;
  const topSkusDelta = Math.max(0, idealTopForCurrentBottom - orderTopSkus);

  const copy = PM_COPY[lang].secTB;
  const ratioStr =
    orderTopBottomSkuRatio !== null
      ? orderTopBottomSkuRatio.toFixed(2)
      : copy.ratioNotAvail;

  let statusBadge: string = copy.statusOptimal;
  let diagnosisTitle = '';
  let diagnosisDetail = '';
  let primaryActionText = '';
  let recommendedPriorityMacro: 'BOTTOM' | 'TOP' | 'BALANCED' = 'BALANCED';

  if (status === 'missing') {
    statusBadge = copy.statusMissing;
    diagnosisTitle =
      lang === 'en'
        ? 'No TOP or BOTTOM SKUs in active order'
        : lang === 'ru'
          ? 'В активном заказе не обнаружены SKU TOP и BOTTOM'
          : 'Nessuno SKU TOP o BOTTOM nell’ordine attivo';
    diagnosisDetail =
      lang === 'en'
        ? 'Upload an order file to calculate the Top/Bottom SKU ratio against the 1.57 benchmark.'
        : lang === 'ru'
          ? 'Загрузите файл заказа для расчёта соотношения SKU Top/Bottom относительно ориентира 1,57.'
          : 'Carica un file ordine per verificare il rapporto Top/Bottom rispetto al target 1,57.';
    primaryActionText =
      lang === 'en'
        ? 'Target reference: 1.57 SKUs.'
        : lang === 'ru'
          ? 'Целевой ориентир: 1,57 SKU.'
          : 'Target consigliato: 1,57 SKU.';
  } else if (status === 'top_heavy') {
    statusBadge = copy.statusTopHeavy;
    recommendedPriorityMacro = 'BOTTOM';
    const ceilRatioText =
      ceilNewRatio !== null ? ceilNewRatio.toFixed(2) : ratioStr;
    const roundExtra =
      roundAdd > 0 && roundAdd !== ceilAdd && roundNewRatio !== null
        ? lang === 'en'
          ? ` (standard rounding: +${roundAdd} BOTTOM → ${roundNewTotal} total, ratio ${roundNewRatio.toFixed(2)})`
          : lang === 'ru'
            ? ` (стандартное округление: +${roundAdd} BOTTOM → всего ${roundNewTotal}, коэфф. ${roundNewRatio.toFixed(2)})`
            : ` (arrotondamento standard: +${roundAdd} BOTTOM → ${roundNewTotal} totali, ratio ${roundNewRatio.toFixed(2)})`
        : '';
    diagnosisTitle =
      lang === 'en'
        ? orderBottomSkus === 0
          ? `${orderTopSkus} TOP SKUs ordered with 0 BOTTOM SKUs`
          : `Top/Bottom SKU ratio at ${ratioStr} (+${Math.abs(deviationPct ?? 0).toFixed(0)}% above target 1.57)`
        : lang === 'ru'
          ? orderBottomSkus === 0
            ? `Заказано ${orderTopSkus} TOP SKU при 0 BOTTOM SKU`
            : `Коэффициент Top/Bottom равен ${ratioStr} (+${Math.abs(deviationPct ?? 0).toFixed(0)}% выше цели 1,57)`
          : orderBottomSkus === 0
            ? `${orderTopSkus} TOP SKU ordinati con 0 BOTTOM SKU`
            : `Rapporto Top/Bottom in SKU a ${ratioStr} (+${Math.abs(deviationPct ?? 0).toFixed(0)}% oltre il target 1,57)`;
    diagnosisDetail =
      lang === 'en'
        ? `Assortment is skewed toward Upper-Body styles (${orderTopSkus} TOP vs ${orderBottomSkus} BOTTOM). Keeping TOP SKUs fixed, add BOTTOM SKUs to bring the ratio down to ≤ 1.57.`
        : lang === 'ru'
          ? `Ассортимент смещён в сторону верха (${orderTopSkus} TOP против ${orderBottomSkus} BOTTOM). Сохраняя TOP SKU, добавьте BOTTOM SKU для достижения коэффициента ≤ 1,57.`
          : `L’assortimento è sbilanciato sui capi superiori (${orderTopSkus} TOP vs ${orderBottomSkus} BOTTOM). Mantenendo fisse le TOP SKU, occorre integrare nuove BOTTOM SKU per rientrare sotto 1,57.`;
    primaryActionText =
      lang === 'en'
        ? `Keep ${orderTopSkus} TOP and add +${ceilAdd} BOTTOM SKUs (recommended ceiling → ${ceilNewTotal} BOTTOM total, new ratio ${ceilRatioText})${roundExtra}.`
        : lang === 'ru'
          ? `Сохраните ${orderTopSkus} TOP и добавьте +${ceilAdd} BOTTOM SKU (с запасом вверх → всего ${ceilNewTotal} BOTTOM, новый коэфф. ${ceilRatioText})${roundExtra}.`
          : `Mantieni le ${orderTopSkus} TOP SKU e aggiungi +${ceilAdd} BOTTOM SKU (consigliata per eccesso → ${ceilNewTotal} BOTTOM totali, nuovo ratio ${ceilRatioText})${roundExtra}.`;
  } else if (status === 'bottom_heavy') {
    statusBadge = copy.statusBottomHeavy;
    recommendedPriorityMacro = 'TOP';
    const ceilRatioText =
      ceilNewRatio !== null ? ceilNewRatio.toFixed(2) : ratioStr;
    const roundExtra =
      roundAdd > 0 && roundAdd !== ceilAdd && roundNewRatio !== null
        ? lang === 'en'
          ? ` (standard rounding: +${roundAdd} TOP → ${roundNewTotal} total, ratio ${roundNewRatio.toFixed(2)})`
          : lang === 'ru'
            ? ` (стандартное округление: +${roundAdd} TOP → всего ${roundNewTotal}, коэфф. ${roundNewRatio.toFixed(2)})`
            : ` (arrotondamento standard: +${roundAdd} TOP → ${roundNewTotal} totali, ratio ${roundNewRatio.toFixed(2)})`
        : '';
    diagnosisTitle =
      lang === 'en'
        ? orderTopSkus === 0
          ? `${orderBottomSkus} BOTTOM SKUs ordered with 0 TOP SKUs`
          : `Top/Bottom SKU ratio at ${ratioStr} (below target 1.57)`
        : lang === 'ru'
          ? orderTopSkus === 0
            ? `Заказано ${orderBottomSkus} BOTTOM SKU при 0 TOP SKU`
            : `Коэффициент Top/Bottom равен ${ratioStr} (ниже цели 1,57)`
          : orderTopSkus === 0
            ? `${orderBottomSkus} BOTTOM SKU ordinati con 0 TOP SKU`
            : `Rapporto Top/Bottom in SKU a ${ratioStr} (sotto il target 1,57)`;
    diagnosisDetail =
      lang === 'en'
        ? `High Bottom breadth (${orderBottomSkus} BOTTOM vs ${orderTopSkus} TOP). Keeping BOTTOM SKUs fixed, add TOP SKUs to raise the ratio to ≥ 1.57.`
        : lang === 'ru'
          ? `Высокая доля низа (${orderBottomSkus} BOTTOM при ${orderTopSkus} TOP). Сохраняя BOTTOM SKU, добавьте TOP SKU для достижения коэффициента ≥ 1,57.`
          : `Elevata ampiezza di Bottom (${orderBottomSkus} BOTTOM vs ${orderTopSkus} TOP). Mantenendo fisse le BOTTOM SKU, occorre aggiungere nuove TOP SKU per raggiungere 1,57.`;
    primaryActionText =
      lang === 'en'
        ? `Keep ${orderBottomSkus} BOTTOM and add +${ceilAdd} TOP SKUs (recommended ceiling → ${ceilNewTotal} TOP total, new ratio ${ceilRatioText})${roundExtra}.`
        : lang === 'ru'
          ? `Сохраните ${orderBottomSkus} BOTTOM и добавьте +${ceilAdd} TOP SKU (с запасом вверх → всего ${ceilNewTotal} TOP, новый коэфф. ${ceilRatioText})${roundExtra}.`
          : `Mantieni le ${orderBottomSkus} BOTTOM SKU e aggiungi +${ceilAdd} TOP SKU (consigliata per eccesso → ${ceilNewTotal} TOP totali, nuovo ratio ${ceilRatioText})${roundExtra}.`;
  } else {
    statusBadge = copy.statusOptimal;
    recommendedPriorityMacro = 'BALANCED';
    const diffText =
      addTarget === 'NONE'
        ? lang === 'en'
          ? 'Exact SKU parity with target 1.57.'
          : lang === 'ru'
            ? 'Точное соответствие целевому ориентиру 1,57.'
            : 'Allineamento pieno con il target consigliato 1,57.'
        : addTarget === 'BOTTOM' && roundAdd >= 1
          ? lang === 'en'
            ? `Within optimal corridor (1.49–1.65). Optional fine-tuning: add +${ceilAdd} BOTTOM SKU (total ${ceilNewTotal} BOTTOM → ratio ${ceilNewRatio?.toFixed(2) ?? '1.57'}).`
            : lang === 'ru'
              ? `В оптимальном коридоре (1,49–1,65). Опционально: добавьте +${ceilAdd} BOTTOM SKU (итого ${ceilNewTotal} BOTTOM → коэфф. ${ceilNewRatio?.toFixed(2) ?? '1,57'}).`
              : `In fascia ottimale (1,49–1,65). Eventuale fine-tuning additivo: aggiungi +${ceilAdd} BOTTOM SKU (totale ${ceilNewTotal} → ratio ${ceilNewRatio?.toFixed(2) ?? '1,57'}).`
          : addTarget === 'TOP' && roundAdd >= 1
            ? lang === 'en'
              ? `Within optimal corridor (1.49–1.65). Optional fine-tuning: add +${ceilAdd} TOP SKU (total ${ceilNewTotal} TOP → ratio ${ceilNewRatio?.toFixed(2) ?? '1.57'}).`
              : lang === 'ru'
                ? `В оптимальном коридоре (1,49–1,65). Опционально: добавьте +${ceilAdd} TOP SKU (итого ${ceilNewTotal} TOP → коэфф. ${ceilNewRatio?.toFixed(2) ?? '1,57'}).`
                : `In fascia ottimale (1,49–1,65). Eventuale fine-tuning additivo: aggiungi +${ceilAdd} TOP SKU (totale ${ceilNewTotal} → ratio ${ceilNewRatio?.toFixed(2) ?? '1,57'}).`
            : lang === 'en'
              ? `Balanced within optimal corridor (1.49–1.65); ${orderTopSkus}/${orderBottomSkus} is already the closest integer mix to 1.57.`
              : lang === 'ru'
                ? `Баланс в норме (1,49–1,65); пропорция ${orderTopSkus}/${orderBottomSkus} — ближайшее целое приближение к 1,57.`
                : `Mix già nella fascia ottimale (1,49–1,65): ${orderTopSkus}/${orderBottomSkus} è già l’approssimazione intera più vicina a 1,57.`;

    diagnosisTitle =
      lang === 'en'
        ? `Balanced mix: ${orderTopSkus} TOP / ${orderBottomSkus} BOTTOM = ${ratioStr} (target 1.57)`
        : lang === 'ru'
          ? `Сбалансированный микс: ${orderTopSkus} TOP / ${orderBottomSkus} BOTTOM = ${ratioStr} (цель 1,57)`
          : `Mix bilanciato: ${orderTopSkus} TOP / ${orderBottomSkus} BOTTOM = ${ratioStr} (target 1,57)`;
    diagnosisDetail =
      lang === 'en'
        ? 'Within the recommended ±5% merchandiser corridor (1.49–1.65) around target ratio 1.57.'
        : lang === 'ru'
          ? 'Внутри рекомендуемого коридора ±5% (1,49–1,65) относительно целевого коэффициента 1,57.'
          : 'All’interno della fascia ottimale merchandiser (±5%: 1,49–1,65) rispetto al target consigliato 1,57.';
    primaryActionText = diffText;
  }

  // Strict Merchandising Rule:
  // Proposals MUST come exclusively from ORDERED Garderobes to complete looks
  // (can be either new/missing SKUs or already-ordered SKUs inside those ordered Garderobes).
  // Absolute prohibition on showing any TOP or BOTTOM not present in ordered Garderobes.
  // Already-ordered SKUs must NEVER be presented as new purchases.
  const effectiveCollection =
    collectionAnalysis ??
    (refRows.length > 0 && orders.length > 0
      ? analyzeCollection(refRows, orders, {}, {}, DEFAULT_LOOK_PHOTOS)
      : null);

  const orderedGarderobes = effectiveCollection
    ? effectiveCollection.garderobes
        .filter(
          (g) =>
            g.units > 0 ||
            g.looks.some((l) => l.units > 0 || l.items.some((it) => it.matched || it.units > 0)),
        )
        .sort(
          (a, b) =>
            b.completeness - a.completeness ||
            b.units - a.units ||
            b.value - a.value ||
            a.gr.localeCompare(b.gr, undefined, {numeric: true}),
        )
    : [];

  const priorityFilterMacro: MacroAnalisiCategory | null =
    recommendedPriorityMacro === 'BOTTOM'
      ? 'BOTTOM'
      : recommendedPriorityMacro === 'TOP'
        ? 'TOP'
        : null;

  interface CandidateAcc {
    joorStyleId: string;
    styleNumber: string;
    styleName: string;
    colorDigits: string;
    colorLabel: string;
    macroAnalisi: MacroAnalisiCategory;
    sottogruppo: string;
    image: string;
    bestGr: string;
    bestGrCompleteness: number;
    grSet: Set<string>;
    completesActiveLooks: Set<string>;
    completesAnyGrLooks: Set<string>;
    inLooks: Set<string>;
    alreadyOrdered: boolean;
    orderedUnits: number;
  }

  const orderedSkuList = [...skuMap.values()];
  const orderedGrCandidatesMap = new Map<string, CandidateAcc>();
  const orderedGarderobeBlocks: TopBottomOrderedGarderobeBlock[] = [];

  // Preserve exact look sequence from the attached Reference CSV file
  const csvLookSeq = new Map<string, number>();
  refRows.forEach((ref, idx) => {
    if (!ref.look) return;
    if (ref.gr && !csvLookSeq.has(`${ref.gr}|${ref.look}`)) {
      csvLookSeq.set(`${ref.gr}|${ref.look}`, idx);
    }
    if (!csvLookSeq.has(ref.look)) {
      csvLookSeq.set(ref.look, idx);
    }
  });

  const candidateSortRank = (acc: CandidateAcc): number => {
    if (!acc.alreadyOrdered && acc.completesActiveLooks.size > 0) return 0; // New item completing an active started look
    if (!acc.alreadyOrdered && acc.completesAnyGrLooks.size > 0) return 1; // New item in ordered GR look
    if (acc.alreadyOrdered && acc.completesActiveLooks.size > 0) return 2;
    return 3; // Already ordered item inside an ordered Garderobe
  };

  for (const g of orderedGarderobes) {
    const isLookOrderedFn = (l: (typeof g.looks)[number]) =>
      l.units > 0 || l.items.some((it) => it.matched || it.units > 0);

    const getLookSeq = (lookId: string): number =>
      csvLookSeq.get(`${g.gr}|${lookId}`) ??
      csvLookSeq.get(lookId) ??
      Number.MAX_SAFE_INTEGER;

    const orderedLooksCount = g.looks.filter(isLookOrderedFn).length;

    const grOrderedLooks = [...g.looks]
      .sort((a, b) => {
        const aOrd = isLookOrderedFn(a) ? 1 : 0;
        const bOrd = isLookOrderedFn(b) ? 1 : 0;
        // Ordered looks first, sorted strictly by descending completeness
        if (aOrd !== bOrd) return bOrd - aOrd;
        if (aOrd === 1 && bOrd === 1) {
          const compDiff = b.completeness - a.completeness;
          if (Math.abs(compDiff) > 0.01) return compDiff;
        }
        // Tie-break (and non-ordered looks): exact sequence from attached CSV file
        const seqDiff = getLookSeq(a.look) - getLookSeq(b.look);
        if (seqDiff !== 0) return seqDiff;
        return compareLooksForDisplay(a.look, b.look);
      })
      .map((l): TopBottomOrderedLookThumb => {
        const isOrd = isLookOrderedFn(l);
        const mappedItems: TopBottomOrderedLookItem[] = [...l.items]
          .sort((ia, ib) => ia.ref.order - ib.ref.order)
          .map((it) => {
            const resolved = resolveMacroAnalisi({
              explicitMacro: it.ref.macroAnalisi,
              explicitSub: it.ref.sottogruppo,
              styleNumber: it.ref.styleNumber || it.ref.rawStyleNumber,
              rawStyleNumber: it.ref.rawStyleNumber,
              colorDigits: it.ref.rawColorCode || it.ref.colorCode,
              key: it.ref.key,
              styleName: it.ref.model,
              specifica: it.ref.specifica,
              isAccessory: it.ref.isAccessory,
            });
            const normM = normalizeMacroAnalisiValue(resolved.macroAnalisi);
            return {
              model: it.ref.model,
              colorCode: it.ref.colorCode,
              styleNumber: it.ref.styleNumber || it.ref.rawStyleNumber || '',
              photo: it.ref.photo,
              matched: it.matched,
              units: it.units,
              value: it.value,
              specifica: it.ref.specifica,
              macroAnalisi: normM || undefined,
              order: it.ref.order,
            };
          });
        return {
          look: l.look,
          gr: g.gr,
          fotolook:
            l.fotolook ||
            l.lookPhoto ||
            l.items.find((i) => i.matched && i.ref.photo)?.ref.photo ||
            l.items.find((i) => i.ref.photo)?.ref.photo ||
            '',
          completeness: l.completeness,
          apparelMatched: l.apparelMatched,
          apparelTotal: l.apparelTotal,
          units: l.units,
          value: l.value,
          isPartial: isOrd && l.completeness < 100,
          isOrdered: isOrd,
          items: mappedItems,
          missingLabels: l.missing.map((m) =>
            [m.ref.model, m.ref.colorCode].filter(Boolean).join(' - '),
          ),
        };
      });

    const perGrMap = new Map<string, CandidateAcc>();

    for (const look of g.looks) {
      const isLookStarted =
        look.units > 0 || look.items.some((it) => it.matched || it.units > 0);
      for (const item of look.items) {
        const resolvedItem = resolveMacroAnalisi({
          explicitMacro: item.ref.macroAnalisi,
          explicitSub: item.ref.sottogruppo,
          styleNumber: item.ref.styleNumber || item.ref.rawStyleNumber,
          rawStyleNumber: item.ref.rawStyleNumber,
          colorDigits: item.ref.rawColorCode || item.ref.colorCode,
          key: item.ref.key,
          styleName: item.ref.model,
          specifica: item.ref.specifica,
          isAccessory: item.ref.isAccessory,
        });
        const normItemMacro = normalizeMacroAnalisiValue(
          resolvedItem.macroAnalisi,
        );
        if (normItemMacro !== 'TOP' && normItemMacro !== 'BOTTOM') continue;
        if (priorityFilterMacro && normItemMacro !== priorityFilterMacro) {
          continue;
        }

        const styleClean = normalizeDigitsToken(
          item.ref.styleNumber || item.ref.rawStyleNumber || '',
        );
        const colorCleanRaw = normalizeDigitsToken(
          item.ref.rawColorCode || item.ref.colorCode || '',
        );
        const colorClean = stripTrailingEightZeros(colorCleanRaw);
        const candKey =
          styleClean && colorClean
            ? `${styleClean}|${colorClean}`
            : `${(item.ref.styleNumber || item.ref.model).trim().toLowerCase()}|${(item.ref.colorCode || item.ref.rawColorCode || '').trim().toLowerCase()}`;

        const itemModelNorm = item.ref.model.trim().toLowerCase();
        const itemColorNorm = item.ref.colorCode.trim().toLowerCase();

        const matchingOrderedSku = orderedSkuList.find((s) => {
          const skuStyleClean = normalizeDigitsToken(s.styleNumber);
          const skuColorClean = stripTrailingEightZeros(
            normalizeDigitsToken(s.colorDigits),
          );
          if (
            styleClean &&
            skuStyleClean === styleClean &&
            (!colorClean || !skuColorClean || skuColorClean === colorClean)
          ) {
            return true;
          }
          const skuModelNorm = s.styleName.trim().toLowerCase();
          const skuColorNorm = s.colorName.trim().toLowerCase();
          return (
            Boolean(itemModelNorm) &&
            skuModelNorm === itemModelNorm &&
            Boolean(itemColorNorm) &&
            (skuColorNorm === itemColorNorm ||
              skuColorNorm.includes(itemColorNorm) ||
              itemColorNorm.includes(skuColorNorm))
          );
        });

        const isAlreadyOrdered = Boolean(
          item.matched ||
            item.units > 0 ||
            (item.ref.key && orderedRefKeys.has(item.ref.key)) ||
            (styleClean &&
              colorClean &&
              orderedCatalogSkuKeys.has(`${styleClean}|${colorClean}`)) ||
            matchingOrderedSku,
        );

        const img =
          item.ref.photo ||
          resolveTruthItemPhoto({
            styleNumber: item.ref.styleNumber || item.ref.rawStyleNumber,
            colorDigits: item.ref.rawColorCode || item.ref.colorCode,
            altColorCode: normalizeDigitsToken(item.ref.colorCode),
            key: item.ref.key,
            styleName: item.ref.model,
          }) ||
          '';

        const upsertAcc = (targetMap: Map<string, CandidateAcc>) => {
          const acc = targetMap.get(candKey) ?? {
            joorStyleId: item.ref.key || `${item.ref.styleNumber}-${g.gr}`,
            styleNumber: item.ref.styleNumber || item.ref.rawStyleNumber || '—',
            styleName: item.ref.model || item.ref.styleNumber || 'SKU',
            colorDigits: item.ref.rawColorCode || item.ref.colorCode || '',
            colorLabel: item.ref.colorCode || item.ref.rawColorCode || '—',
            macroAnalisi: normItemMacro,
            sottogruppo: resolvedItem.sottogruppo || normItemMacro,
            image: img,
            bestGr: g.gr,
            bestGrCompleteness: g.completeness,
            grSet: new Set<string>(),
            completesActiveLooks: new Set<string>(),
            completesAnyGrLooks: new Set<string>(),
            inLooks: new Set<string>(),
            alreadyOrdered: isAlreadyOrdered,
            orderedUnits: matchingOrderedSku?.units ?? item.units ?? 0,
          };

          acc.grSet.add(g.gr);
          acc.inLooks.add(look.look);
          if (!isAlreadyOrdered && !item.matched) {
            acc.completesAnyGrLooks.add(look.look);
            if (isLookStarted) {
              acc.completesActiveLooks.add(look.look);
            }
          }
          if (isAlreadyOrdered) {
            acc.alreadyOrdered = true;
            acc.orderedUnits = Math.max(
              acc.orderedUnits,
              matchingOrderedSku?.units ?? item.units ?? 0,
            );
          }
          if (!acc.image && img) acc.image = img;
          if (g.completeness > acc.bestGrCompleteness) {
            acc.bestGr = g.gr;
            acc.bestGrCompleteness = g.completeness;
          }

          targetMap.set(candKey, acc);
        };

        upsertAcc(orderedGrCandidatesMap);
        upsertAcc(perGrMap);
      }
    }

    const sortedPerGr = [...perGrMap.values()].sort((a, b) => {
      const rankDiff = candidateSortRank(a) - candidateSortRank(b);
      if (rankDiff !== 0) return rankDiff;
      const actDiff = b.completesActiveLooks.size - a.completesActiveLooks.size;
      if (actDiff !== 0) return actDiff;
      const missDiff = b.completesAnyGrLooks.size - a.completesAnyGrLooks.size;
      if (missDiff !== 0) return missDiff;
      const aHasImg = a.image ? 0 : 1;
      const bHasImg = b.image ? 0 : 1;
      if (aHasImg !== bHasImg) return aHasImg - bHasImg;
      return a.styleName.localeCompare(b.styleName);
    });

    const grProposals: TopBottomGarderobeProposal[] = sortedPerGr.map((acc) => {
      const activeSet = acc.completesActiveLooks;
      const activeList = [...activeSet].sort((a, b) =>
        compareLooksForDisplay(a, b),
      );
      const otherIncompleteList = [...acc.completesAnyGrLooks]
        .filter((lk) => !activeSet.has(lk))
        .sort((a, b) => compareLooksForDisplay(a, b));
      const completesList = [...activeList, ...otherIncompleteList];
      const inLooksList = [...acc.inLooks].sort((a, b) =>
        compareLooksForDisplay(a, b),
      );
      return {
        joorStyleId: acc.joorStyleId,
        styleNumber: acc.styleNumber,
        styleName: acc.styleName,
        colorDigits: acc.colorDigits,
        colorLabel: acc.colorLabel,
        macroAnalisi: acc.macroAnalisi,
        sottogruppo: acc.sottogruppo,
        image: acc.image,
        gr: g.gr,
        completesLooks: completesList,
        inLooks: inLooksList,
        alreadyOrdered: acc.alreadyOrdered,
        orderedUnits: acc.orderedUnits,
      };
    });

    orderedGarderobeBlocks.push({
      gr: g.gr,
      completeness: g.completeness,
      completeLooks: g.completeLooks,
      orderedLooksCount,
      totalLooks: g.looks.length,
      units: g.units,
      value: g.value,
      orderedLooks: grOrderedLooks,
      proposals: grProposals,
    });
  }

  const sortedOrderedGrCandidates = [...orderedGrCandidatesMap.values()].sort(
    (a, b) => {
      const rankDiff = candidateSortRank(a) - candidateSortRank(b);
      if (rankDiff !== 0) return rankDiff;
      const actDiff = b.completesActiveLooks.size - a.completesActiveLooks.size;
      if (actDiff !== 0) return actDiff;
      const missDiff = b.completesAnyGrLooks.size - a.completesAnyGrLooks.size;
      if (missDiff !== 0) return missDiff;
      const compDiff = b.bestGrCompleteness - a.bestGrCompleteness;
      if (Math.abs(compDiff) > 0.01) return compDiff;
      const aHasImg = a.image ? 0 : 1;
      const bHasImg = b.image ? 0 : 1;
      if (aHasImg !== bHasImg) return aHasImg - bHasImg;
      return a.styleName.localeCompare(b.styleName);
    },
  );

  const toSuggestion = (acc: CandidateAcc): TopBottomCatalogSuggestion => {
    const completesList =
      acc.completesActiveLooks.size > 0
        ? [...acc.completesActiveLooks]
        : [...acc.completesAnyGrLooks];
    completesList.sort((a, b) => compareLooksForDisplay(a, b));
    const inLooksList = [...acc.inLooks].sort((a, b) =>
      compareLooksForDisplay(a, b),
    );
    const grList = [...acc.grSet].sort((a, b) =>
      a.localeCompare(b, undefined, {numeric: true}),
    );
    return {
      joorStyleId: acc.joorStyleId,
      styleNumber: acc.styleNumber,
      styleName: acc.styleName,
      colorDigits: acc.colorDigits,
      colorLabel: acc.colorLabel,
      macroAnalisi: acc.macroAnalisi,
      sottogruppo: acc.sottogruppo,
      image: acc.image,
      gr: acc.bestGr,
      grList,
      completesLooks: completesList,
      inLooks: inLooksList,
      alreadyOrdered: acc.alreadyOrdered,
      orderedUnits: acc.orderedUnits,
      garderobeCompleteness: Number(acc.bestGrCompleteness.toFixed(0)),
    };
  };

  let recommendedCatalogSkus: TopBottomCatalogSuggestion[];
  if (!priorityFilterMacro) {
    const tops = sortedOrderedGrCandidates
      .filter((c) => c.macroAnalisi === 'TOP')
      .map(toSuggestion);
    const bottoms = sortedOrderedGrCandidates
      .filter((c) => c.macroAnalisi === 'BOTTOM')
      .map(toSuggestion);
    const mixed: TopBottomCatalogSuggestion[] = [];
    let ti = 0;
    let bi = 0;
    while (mixed.length < 24 && (ti < tops.length || bi < bottoms.length)) {
      if (ti < tops.length) mixed.push(tops[ti++]);
      if (mixed.length < 24 && bi < bottoms.length) mixed.push(bottoms[bi++]);
      if (mixed.length < 24 && ti < tops.length) mixed.push(tops[ti++]);
    }
    recommendedCatalogSkus = mixed;
  } else {
    recommendedCatalogSkus = sortedOrderedGrCandidates
      .slice(0, 24)
      .map(toSuggestion);
  }

  return {
    orderTopSkus,
    orderBottomSkus,
    orderTopBottomSkuRatio,
    targetRatioSku,
    targetRatioDisplay,
    catalogTopSkus: CATALOG_BENCHMARK_COUNTS.TOP,
    catalogBottomSkus: CATALOG_BENCHMARK_COUNTS.BOTTOM,
    catalogTotalSkus,
    deltaRatio,
    deviationPct,
    topStylesCount,
    bottomStylesCount,
    styleRatio,
    topUnits,
    bottomUnits,
    unitsRatio,
    topValue,
    bottomValue,
    valueRatio,
    totalOrderedSkus,
    totalOrderedUnits,
    totalOrderedValue,
    status,
    statusBadge,
    diagnosisTitle,
    diagnosisDetail,
    idealBottomForCurrentTop,
    bottomSkusDelta,
    idealTopForCurrentBottom,
    topSkusDelta,
    rebalanceCalc,
    primaryActionText,
    macroBreakdown,
    subgroups,
    topSubgroups,
    bottomSubgroups,
    orderedSkus,
    recommendedCatalogSkus,
    orderedGarderobeBlocks,
    recommendedPriorityMacro,
    hasSellOutData,
    totalSellOutPurchased,
    totalSellOutFullPriceSold,
    totalSellOutFullPricePct,
  };
}

