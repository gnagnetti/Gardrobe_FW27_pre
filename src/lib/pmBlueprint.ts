import {resolveLuisaColorCode, resolveMacroAnalisi} from './macroAnalisiDb';
import type {PmLang} from './pmI18n';
import type {
  OrderReportReconciliation,
  OrderRow,
  OrderStats,
  PmColorClass,
  RefRow,
  SellOutRow,
} from '../types/garderobe';

export type BlueprintCategory =
  | 'TOPS'
  | 'BOTTOMS'
  | 'CAPISPALLA/GIACCHE'
  | 'INTERI'
  | 'ACCESSORI'
  | 'DA VERIFICARE';

export type BlueprintConfidence = 'high' | 'medium' | 'low' | 'na';
export type BlueprintStatus = 'ok' | 'over' | 'under' | 'na';
export type BlueprintRiskLevel = 'low' | 'medium' | 'high';

export interface BlueprintCruscottoRow {
  section: 'category' | 'ratio' | 'priceTier';
  label: string;
  histPct: string;
  orderPct: string;
  deltaStr: string;
  implicitStStr: string;
  status: BlueprintStatus;
  confidence: BlueprintConfidence;
}

export interface BlueprintAction {
  priority: number;
  verbKey: 'increase' | 'cut' | 'shift' | 'confirm';
  verbLabel: string;
  actionText: string;
  supportingData: string;
  deltaUnits: number;
  deltaCostEur: number;
  deltaRetailEur: number | null;
  riskIfSkipped: string;
  confidence: BlueprintConfidence;
}

export interface BlueprintSimulationSnapshot {
  units: number;
  costEur: number;
  retailEur: number | null;
  topsBottomsUnitsRatio: number | null;
  topsBottomsValueRatio: number | null;
  topTierSharePct: number | null;
  categoryShares: Record<BlueprintCategory, number>;
}

export interface BlueprintTopModelImpact {
  styleNumber: string;
  styleName: string;
  colorName: string;
  category: BlueprintCategory;
  units: number;
  costEur: number;
  retailEur: number | null;
  histStPct: number | null;
  implicitStPct: number | null;
  relativeIndex: number | null;
  confidence: BlueprintConfidence;
  note: string;
}

export interface BlueprintCategoryRow {
  category: BlueprintCategory;
  histPurchased: number;
  histSold: number;
  histStPct: number | null;
  histValue: number;
  histSharePct: number | null;
  orderUnits: number;
  orderCost: number;
  orderRetail: number | null;
  orderSharePct: number;
  expectedDemand: number;
  implicitStPct: number | null;
  relativeIndex: number | null;
  objectiveUnits: number | null;
  status: BlueprintStatus;
  confidence: BlueprintConfidence;
  hasStockoutCensor: boolean;
}

export interface BlueprintSizeBucketRow {
  size: string;
  histPurchased: number;
  histPurchasedKnown?: boolean;
  histSold: number;
  histStPct: number | null;
  isStockout: boolean;
  priorityHigh8w: boolean;
  targetCurvePct: number | null;
  orderUnits: number;
  orderPct: number;
  deltaPp: number | null;
  implicitStPct: number | null;
  relativeIndex: number | null;
}

export interface BlueprintSizeCategorySection {
  sectionTitle: string;
  categoryKey: string;
  scaleType: 'IT' | 'FOOTWEAR' | 'TU';
  orderUnits: number;
  orderCost: number;
  histSoldTotal: number;
  histPurchasedTotal: number;
  histStTotalPct?: number | null;
  unsizedStockNote?: string | null;
  hasExplicitOrderSizes: boolean;
  fitSummary: {oversize: number; slim: number; regular: number};
  rows: BlueprintSizeBucketRow[];
}

export interface BlueprintColorFamilyRow {
  family: string;
  kind: 'continuativo' | 'moda' | 'metalli';
  histPurchased: number;
  histSold: number;
  histStPct: number | null;
  orderModels: number;
  orderCategories: number;
  orderUnits: number;
  orderCost: number;
  orderRetail: number | null;
  orderSharePct: number;
  implicitStPct: number | null;
  relativeIndex: number | null;
  status: BlueprintStatus;
  confidence: BlueprintConfidence;
}

export interface BlueprintColorOrphan {
  family: string;
  deliveryScope: string;
  styleNumber: string;
  styleName: string;
  category: BlueprintCategory;
  units: number;
  costEur: number;
  retailEur: number | null;
  reason: string;
  hasNeutralMitigant: boolean;
}

export interface BlueprintPriceTierThreshold {
  category: BlueprintCategory;
  entryMax: number;
  coreMax: number;
  histSoldUnits: number;
}

export interface BlueprintPriceTierRow {
  tier: 'Entry' | 'Core' | 'Top';
  histSharePct: number | null;
  histStPct: number | null;
  orderUnits: number;
  orderSharePct: number | null;
  orderCost: number;
  orderRetail: number | null;
  deltaPp: number | null;
  status: BlueprintStatus;
  confidence: BlueprintConfidence;
}

export interface RevisedOrderLine {
  category: BlueprintCategory;
  styleNumber: string;
  styleName: string;
  colorName: string;
  size: string;
  qtyDraft: number;
  qtyProposed: number;
  deltaQty: number;
  unitCost: number;
  deltaCost: number;
  unitRetail: number | null;
  deltaRetail: number | null;
  reason: string;
}

export interface PmBlueprintReport {
  lang: PmLang;
  meta: {
    season: string;
    storeCluster: string;
    clientProfile: string;
    budgetOtbCost: number;
    budgetTolerancePct: number;
    minLotNote: string;
    chaseNote: string;
    deliveryCalendarNote: string;
    historyWindowNote: string;
    expectedGrowthPct: number;
    outerwearInTopBottom: false;
    valueBaseMode: 'retail' | 'cost_fallback';
    valueBaseLabel: string;
    hasSellOut: boolean;
  };
  blockingAnomalies: string[];
  phase0: {
    isPartial: boolean;
    unclassifiedUnits: number;
    unclassifiedPct: number;
    orderRows: number;
    orderUnits: number;
    orderCostTotal: number;
    orderRetailTotal: number | null;
    zeroPriceRows: number;
    duplicateSkuCount: number;
    anomalousSizes: string[];
    sellOutPresent: boolean;
    sellOutRows: number;
    sellOutPurchased: number;
    sellOutSoldFullPrice: number;
    sellOutBaseUsed: 'purchased' | 'stock' | 'none';
    stOver100Count: number;
    stOver100Units: number;
    otherAnomalies: string[];
  };
  verdict: {
    overallRisk: BlueprintRiskLevel;
    overBuyHighMedCostPct: number;
    issueType: 'level' | 'mix' | 'solid';
    lines: string[];
  };
  cruscotto: BlueprintCruscottoRow[];
  actions: BlueprintAction[];
  simulation: {
    appliedCount: number;
    before: BlueprintSimulationSnapshot;
    after: BlueprintSimulationSnapshot;
    budgetDeltaEur: number;
    budgetDeltaPct: number;
    withinBudgetConstraint: boolean;
    recheckNote: string;
  };
  pillar1Categories: {
    rows: BlueprintCategoryRow[];
    totalOrderUnits: number;
    totalOrderCost: number;
    totalOrderRetail: number | null;
    totalHistPurchased: number;
    totalHistSold: number;
    totalHistStPct: number | null;
    totalExpectedDemand: number;
    totalImplicitStPct: number | null;
    ceremonyUnits: number;
    ceremonyCost: number;
    ceremonyPct: number;
    ceremonyRiskNote: string | null;
    topModels: BlueprintTopModelImpact[];
  };
  pillar2TopBottom: {
    benchmarkRatio: number;
    histUnitsRatio: number | null;
    histValueRatio: number | null;
    histConfidence: BlueprintConfidence;
    targetRatio: number;
    orderUnitsRatioVarA: number | null;
    orderUnitsRatioVarB: number | null;
    orderValueRatio: number | null;
    topsUnits: number;
    bottomsUnits: number;
    twinSetUnits: number;
    topsValue: number;
    bottomsValue: number;
    outerwearUnits: number;
    outerwearCost: number;
    statusVs167: 'ok' | 'over_bottoms' | 'under_bottoms' | 'na';
    statusVsTarget: 'ok' | 'over_bottoms' | 'under_bottoms' | 'na';
    valueStatusNote: string | null;
    rebalanceSuggestion: string;
    topModels: BlueprintTopModelImpact[];
  };
  pillar3SizeCurve: {
    sections: BlueprintSizeCategorySection[];
    stockouts: Array<{
      category: string;
      size: string;
      purchased: number;
      sold: number;
      stPct: number;
      priorityHigh8w: boolean;
    }>;
    topModels: BlueprintTopModelImpact[];
  };
  pillar4Colors: {
    hasDeliveryCalendar: boolean;
    continuativiCost: number;
    continuativiPct: number;
    modaCost: number;
    modaPct: number;
    metalliCost: number;
    families: BlueprintColorFamilyRow[];
    orphans: BlueprintColorOrphan[];
    coreContinuativiGaps: string[];
    colorMappings: string[];
    topModels: BlueprintTopModelImpact[];
  };
  pillar5PriceArch: {
    calculable: boolean;
    missingReason: string | null;
    histAvgRetail: number | null;
    orderAvgRetail: number | null;
    inflationPct: number | null;
    inflationAlert: boolean;
    thresholds: BlueprintPriceTierThreshold[];
    tiers: BlueprintPriceTierRow[];
    totalHistPurchased: number;
    totalHistSold: number;
    totalHistStPct: number | null;
    entryLookNote: string;
    topModels: BlueprintTopModelImpact[];
  };
  section5Notes: {
    nonCalculable: string[];
    toVerifyProducts: Array<{
      styleNumber: string;
      styleName: string;
      units: number;
      costEur: number;
    }>;
    assumptions: string[];
    colorMappingSummary: string[];
    methodologyLines: string[];
  };
  revisedOrderLines: RevisedOrderLine[];
}

export function fmtNumIt(val: number, decimals = 1): string {
  if (!Number.isFinite(val)) return 'N/D';
  return val.toLocaleString('it-IT', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
}

export function fmtRatioIt(val: number | null): string {
  if (val === null || !Number.isFinite(val)) return 'N/D';
  return `${val.toLocaleString('it-IT', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  })}:1`;
}

export function fmtPctIt(val: number | null): string {
  if (val === null || !Number.isFinite(val)) return 'N/D';
  return `${val.toLocaleString('it-IT', {
    minimumFractionDigits: 1,
    maximumFractionDigits: 1,
  })}%`;
}

export function fmtEurIt(val: number | null, exact = false): string {
  if (val === null || !Number.isFinite(val)) return 'N/D';
  const hasCents = exact && Math.abs(val - Math.round(val)) > 0.004;
  return `€ ${val.toLocaleString('it-IT', {
    minimumFractionDigits: hasCents ? 2 : 0,
    maximumFractionDigits: hasCents ? 2 : 0,
  })}`;
}

export function getBlueprintConfidence(purchased: number): BlueprintConfidence {
  if (purchased >= 30) return 'high';
  if (purchased >= 10) return 'medium';
  if (purchased > 0) return 'low';
  return 'na';
}

function classifyBlueprintCategory(params: {
  explicitMacro?: string;
  explicitSub?: string;
  styleNumber?: string;
  rawStyleNumber?: string;
  colorDigits?: string;
  altColorCode?: string;
  key?: string;
  styleName?: string;
  specifica?: string;
  category?: string;
  subcategory?: string;
  isAccessory?: boolean;
}): {
  category: BlueprintCategory;
  isTwinSet: boolean;
  isFootwear: boolean;
  isCeremony: boolean;
  fit: 'oversize' | 'slim' | 'regular';
} {
  const combined = `${params.styleName ?? ''} ${params.category ?? ''} ${params.subcategory ?? ''} ${params.specifica ?? ''} ${params.explicitSub ?? ''}`.toLowerCase();

  const isTwinSet = /\btwin[\s-]*set\b/.test(combined);
  const isFootwear = /\b(scarp\w*|calzatur\w*|shoes?|stival\w*|boots?|sandal\w*|pumps?|decollet\w*|décollet\w*|mocassin\w*|sneakers?|ballerin\w*)\b/i.test(
    combined,
  );
  const isCeremony = /\b(cerimoni\w*|cocktail|sera|evening|elegant\w*|long\s*dress|gown|gala)\b/i.test(
    combined,
  );
  const fit: 'oversize' | 'slim' | 'regular' =
    /\b(over(?:size)?|morbid[oaie]|relax(?:ed)?|boxy|ampio|ampia)\b/i.test(combined)
      ? 'oversize'
      : /\b(slim|aderent[ei]|fit(?:ted)?|sagomat[oaie]|asciutt[oaie]|stretch)\b/i.test(
            combined,
          )
        ? 'slim'
        : 'regular';

  // Ambiguous sets/suits first unless cleanly resolved
  if (/\b(completo|tailleur|suit\s*set|co-ord\s*set)\b/i.test(combined)) {
    return {category: 'DA VERIFICARE', isTwinSet, isFootwear, isCeremony, fit};
  }

  // Footwear & Accessories
  if (
    isFootwear ||
    params.isAccessory ||
    /\b(bors[ae]|bags?|handbag|cintur\w*|belts?|foulard|sciarp\w*|scarf|scarves|bijoux|gioiell\w*|collan\w*|braccial\w*|orecchin\w*|anell\w*|spill[ae]|brooch\w*|cappell\w*|hat|occhial\w*|sunglass\w*|portafogl\w*|wallet|accessor\w*)\b/i.test(
      combined,
    )
  ) {
    return {category: 'ACCESSORI', isTwinSet, isFootwear, isCeremony, fit};
  }

  // Outerwear / Jackets (always separated from Tops:Bottoms)
  if (
    /\b(capispall\w*|cappott\w*|coats?|overcoat\w*|piumin\w*|down\s*jacket\w*|giacc\w*|jackets?|blazer\w*|gilet\s*sartorial\w*|gilet\s*imbott\w*|trench\w*|cardigan[\s-]*giacca|caban|parka|spolverin\w*|mantell\w*|cape|shearling|montone|pellicci\w*|bolero)\b/i.test(
      combined,
    )
  ) {
    return {category: 'CAPISPALLA/GIACCHE', isTwinSet, isFootwear, isCeremony, fit};
  }

  // Interi (dresses, ceremony, jumpsuits, shirt-dresses)
  if (
    /\b(abit[oi]|dress\w*|gown\w*|cerimoni\w*|cocktail|tut[ae]|tutin[ae]|jumpsuit\w*|camici[ae][\s-]*abito|shirt[\s-]*dress|caftan\w*|kaftan\w*)\b/i.test(
      combined,
    )
  ) {
    return {category: 'INTERI', isTwinSet, isFootwear, isCeremony, fit};
  }

  // Bottoms (trousers, skirts)
  if (
    /\b(pantalon\w*|trousers?|pants?|gonn[ae]|skirts?|shorts|bermuda|jeans|denim|culott\w*|leggings?)\b/i.test(
      combined,
    )
  ) {
    return {category: 'BOTTOMS', isTwinSet, isFootwear, isCeremony, fit};
  }

  // Tops (knitwear, shirts, blouses, tee, top, twin-set)
  if (
    isTwinSet ||
    /\b(magli\w*|knit\w*|pullover\w*|cardigan\w*|gilet|camici\w*|blus\w*|shirts?|blouses?|t[\s-]*shirts?|tops?|sottogiacca|polo|dolcevit\w*|cashmere|sweater\w*|canott\w*|felp[ae]|casacc\w*)\b/i.test(
      combined,
    )
  ) {
    return {category: 'TOPS', isTwinSet, isFootwear, isCeremony, fit};
  }

  // Fallback to JOOR / Macro Analisi DB resolution
  const resolved = resolveMacroAnalisi({
    explicitMacro: params.explicitMacro,
    explicitSub: params.explicitSub,
    styleNumber: params.styleNumber,
    rawStyleNumber: params.rawStyleNumber,
    colorDigits: params.colorDigits,
    altColorCode: params.altColorCode,
    key: params.key,
    styleName: params.styleName,
    specifica: params.specifica,
    category: params.category,
    subcategory: params.subcategory,
    isAccessory: params.isAccessory,
  });

  if (resolved.macroAnalisi === 'TOP') {
    return {category: 'TOPS', isTwinSet, isFootwear, isCeremony, fit};
  }
  if (resolved.macroAnalisi === 'BOTTOM') {
    return {category: 'BOTTOMS', isTwinSet, isFootwear, isCeremony, fit};
  }
  if (resolved.macroAnalisi === 'OUTERWEAR') {
    return {category: 'CAPISPALLA/GIACCHE', isTwinSet, isFootwear, isCeremony, fit};
  }
  if (resolved.macroAnalisi === 'ABITI/TUTE') {
    return {category: 'INTERI', isTwinSet, isFootwear, isCeremony, fit};
  }
  if (resolved.macroAnalisi === 'ACCESSORI' || resolved.macroAnalisi === 'CALZATURE') {
    return {
      category: 'ACCESSORI',
      isTwinSet,
      isFootwear: resolved.macroAnalisi === 'CALZATURE' || isFootwear,
      isCeremony,
      fit,
    };
  }

  return {category: 'DA VERIFICARE', isTwinSet, isFootwear, isCeremony, fit};
}

function normalizeBlueprintColor(
  rawColor: string,
  colorOverrides?: Record<string, PmColorClass>,
  dynamicColorMap?: Map<string, string>,
): {
  family: string;
  kind: 'continuativo' | 'moda' | 'metalli';
  mappingRule: string;
} {
  const cleaned = rawColor.trim();
  const resolved = resolveLuisaColorCode(cleaned, dynamicColorMap);
  const low = resolved.toLowerCase().replace(/[_/]+/g, ' ');
  const rawLow = cleaned.toLowerCase().replace(/[_/]+/g, ' ');
  const override =
    colorOverrides?.[low] ??
    colorOverrides?.[rawLow] ??
    colorOverrides?.[cleaned];

  let family = 'Altro / Neutro';
  let defaultKind: 'continuativo' | 'moda' | 'metalli' = 'continuativo';

  if (/\b(ner[oi]|black|antracite|charcoal|fumo|ebano|pece|neropanna)\b/i.test(low)) {
    family = 'Nero';
    defaultKind = 'continuativo';
  } else if (/\b(bianc\w*|white|panna|ivory|avorio|ecru|écru|crema|latte|ghiaccio|champagne|margarina)\b/i.test(low)) {
    family = 'Bianco / Panna';
    defaultKind = 'continuativo';
  } else if (/\b(cammell\w*|camel|beige|sabbia|tortora|nocciola|caramello|cappuccino|biscotto|cuoio|khaki|cognac|tabacco)\b/i.test(low)) {
    family = 'Cammello / Beige';
    defaultKind = 'continuativo';
  } else if (/\b(cipria|blush|nude|carne|rosa\s*cipria|rosa\s*antico|malva\s*tenue)\b/i.test(low)) {
    family = 'Cipria';
    defaultKind = 'continuativo';
  } else if (/\b(blu\s*elettric\w*|elettric\w*|cobalto|royal|celeste|turchese|azzurr\w*|carta\s*da\s*zucchero|ciano|petrolio\s*chiar\w*)\b/i.test(low)) {
    family = 'Blu Elettrico / Azzurro';
    defaultKind = 'moda';
  } else if (/\b(blu\s*navy|navy|blu\s*notte|blu\s*scuro|blu\s*marino|blu\s*dark|blu|indigo|avio)\b/i.test(low)) {
    family = 'Blu Navy';
    defaultKind = 'continuativo';
  } else if (/\b(grigi\w*|grey|gray|stone|perla|melange|piombo)\b/i.test(low)) {
    family = 'Grigio';
    defaultKind = 'continuativo';
  } else if (/\b(marron\w*|brown|fango|marmotta|cioccolat\w*|cacao|fondente|espresso|caffe|caffè|castagno)\b/i.test(low)) {
    family = 'Marrone / Terre';
    defaultKind = 'continuativo';
  } else if (/\b(fucsia|magenta|shocking|hot\s*pink|lampone|ciliegia\s*acces\w*)\b/i.test(low)) {
    family = 'Fucsia / Magenta';
    defaultKind = 'moda';
  } else if (/\b(ross[oi]|red|bordeaux|burgundy|prugna|susina|rubino|corallo|scarlatto|vino|ruggine|terracotta)\b/i.test(low)) {
    family = 'Rosso / Bordeaux';
    defaultKind = 'moda';
  } else if (/\b(verd\w*|green|smeraldo|salvia|muschio|oliva|bosco|lime|petrolio|pavone)\b/i.test(low)) {
    family = 'Verde';
    defaultKind = 'moda';
  } else if (/\b(pastell\w*|lilla|lavanda|menta|rosa|pesca|albicocca|orchidea|glicine)\b/i.test(low)) {
    family = 'Pastelli / Rosa';
    defaultKind = 'moda';
  } else if (/\b(giall\w*|yellow|senape|ocra|aranci\w*|orange|sole|limone|oro\s*tess\w*)\b/i.test(low)) {
    family = 'Giallo / Senape / Arancio';
    defaultKind = 'moda';
  } else if (/\b(fantasi\w*|stamp\w*|print\w*|multicolor|geometric\w*|animalier|fior\w*|righe|check)\b/i.test(low)) {
    family = 'Fantasie / Stampe';
    defaultKind = 'moda';
  } else if (/\b(oro|gold|argento|silver|nickel|platino|metall\w*|ottone|tartarug\w*|bronzo)\b/i.test(low)) {
    family = 'Metalli / Finiture';
    defaultKind = 'metalli';
  }

  const kind: 'continuativo' | 'moda' | 'metalli' =
    defaultKind === 'metalli'
      ? 'metalli'
      : override === 'carryover'
        ? 'continuativo'
        : override === 'fashion'
          ? 'moda'
          : defaultKind;

  return {
    family,
    kind,
    mappingRule: `${cleaned || 'N/D'}${resolved !== cleaned ? ` (${resolved})` : ''} -> ${family}`,
  };
}

const IT_APPAREL_SCALE = ['38', '40', '42', '44', '46', '48', '50'] as const;

function normalizeOrderSizeForBlueprint(
  rawSize: string,
  isFootwear: boolean,
): {
  scale: 'IT' | 'FOOTWEAR' | 'TU';
  size: string;
  isAnomalous: boolean;
} {
  const s = rawSize.trim().toUpperCase().replace(/^IT\s*|^EU\s*/i, '');
  if (!s) return {scale: 'TU', size: 'TU', isAnomalous: false};
  if (['TU', 'OS', 'U', 'UNICA', 'ONE SIZE', 'ONESIZE'].includes(s)) {
    return {scale: 'TU', size: 'TU', isAnomalous: false};
  }
  if (isFootwear) {
    const num = Number(s.replace(',', '.'));
    if (Number.isFinite(num) && num >= 34 && num <= 44) {
      return {scale: 'FOOTWEAR', size: String(num), isAnomalous: false};
    }
    return {scale: 'FOOTWEAR', size: s, isAnomalous: !/^\d{2}/.test(s)};
  }
  const alphaMap: Record<string, string> = {
    XXS: '38',
    XS: '40',
    '38/40': '40',
    '38-40': '40',
    'XS/S': '40',
    'XS-S': '40',
    S: '42',
    '42/44': '44',
    '42-44': '44',
    'S/M': '44',
    'S-M': '44',
    M: '46',
    'M/L': '46',
    'M-L': '46',
    ML: '46',
    L: '48',
    'L/XL': '48',
    'L-XL': '48',
    XL: '50',
    XXL: '50',
    '2XL': '50',
  };
  if (alphaMap[s]) return {scale: 'IT', size: alphaMap[s], isAnomalous: false};
  if (IT_APPAREL_SCALE.includes(s as (typeof IT_APPAREL_SCALE)[number])) {
    return {scale: 'IT', size: s, isAnomalous: false};
  }
  if (/^(34|36|52|54)$/.test(s)) {
    return {scale: 'IT', size: s, isAnomalous: false};
  }
  return {scale: 'IT', size: s, isAnomalous: true};
}

const BLUEPRINT_TRANSLATIONS = {
  it: {
    conf: {high: 'Alta', medium: 'Media', low: 'Bassa', na: 'N/D'},
    status: {ok: 'OK', over: 'Sovra-esposto', under: 'Sotto-esposto', na: 'N/D'},
    risk: {low: 'Basso', medium: 'Medio', high: 'Alto'},
    verbs: {
      increase: 'AUMENTA',
      cut: 'TAGLIA',
      shift: 'SPOSTA',
      confirm: 'CONFERMA',
    },
    issueLabels: {
      level: 'LIVELLO (Volume)',
      mix: 'MIX (Allocazione)',
      solid: 'ORDINE SOLIDO',
    },
    tbStatus: {
      ok: 'OK',
      over_bottoms: 'Bottoms sovra-esposti (mancano top abbinabili)',
      under_bottoms: 'Bottoms sotto-esposti (rischio carenza abbinamenti)',
      na: 'N/D',
    },
  },
  en: {
    conf: {high: 'High', medium: 'Medium', low: 'Low', na: 'N/A'},
    status: {ok: 'OK', over: 'Over-exposed', under: 'Under-exposed', na: 'N/A'},
    risk: {low: 'Low', medium: 'Medium', high: 'High'},
    verbs: {
      increase: 'INCREASE',
      cut: 'CUT',
      shift: 'SHIFT',
      confirm: 'CONFIRM',
    },
    issueLabels: {
      level: 'LEVEL (Volume)',
      mix: 'MIX (Allocation)',
      solid: 'SOLID ORDER',
    },
    tbStatus: {
      ok: 'OK',
      over_bottoms: 'Bottoms over-exposed (missing matching tops)',
      under_bottoms: 'Bottoms under-exposed (lost outfit pairing risk)',
      na: 'N/A',
    },
  },
  ru: {
    conf: {high: 'Высокая', medium: 'Средняя', low: 'Низкая', na: 'Н/Д'},
    status: {ok: 'OK', over: 'Переэкспонировано', under: 'Недоэкспонировано', na: 'Н/Д'},
    risk: {low: 'Низкий', medium: 'Средний', high: 'Высокий'},
    verbs: {
      increase: 'УВЕЛИЧИТЬ',
      cut: 'СОКРАТИТЬ',
      shift: 'ПЕРЕРАСПРЕДЕЛИТЬ',
      confirm: 'ПОДТВЕРДИТЬ',
    },
    issueLabels: {
      level: 'УРОВЕНЬ (Объём)',
      mix: 'МИКС (Распределение)',
      solid: 'СБАЛАНСИРОВАННЫЙ ЗАКАЗ',
    },
    tbStatus: {
      ok: 'OK',
      over_bottoms: 'Перевес Bottoms (нехватка верхов для комплекта)',
      under_bottoms: 'Дефицит Bottoms (риск потери парных продаж)',
      na: 'Н/Д',
    },
  },
} as const;

export function computePmBlueprintReport(params: {
  orders: OrderRow[];
  refRows: RefRow[];
  sellOutRows?: SellOutRow[];
  colorOverrides?: Record<string, PmColorClass>;
  orderStats?: OrderStats | null;
  reconciliation?: OrderReportReconciliation;
  marketLabel?: string;
  sellOutFileName?: string | null;
  lang?: PmLang;
}): PmBlueprintReport {
  const {
    orders,
    refRows,
    sellOutRows = [],
    colorOverrides,
    orderStats,
    reconciliation,
    marketLabel = 'ALL',
    sellOutFileName,
    lang = 'it',
  } = params;

  const tr = BLUEPRINT_TRANSLATIONS[lang] ?? BLUEPRINT_TRANSLATIONS.it;

  // Lookup catalog refs & color code dictionary
  const refByKey = new Map<string, RefRow>();
  const refByStyle = new Map<string, RefRow>();
  const refByModel = new Map<string, RefRow>();
  const colorCodeToLabel = new Map<string, string>();
  const registerColorCodeLabel = (rawCode: string, label: string) => {
    const cleanLbl = label.trim();
    if (!rawCode || !cleanLbl || /^\d+$/.test(cleanLbl)) return;
    const digitsOnly = rawCode.replace(/\D/g, '');
    if (!digitsOnly) return;
    const noZero = digitsOnly.replace(/^0+/, '');
    if (noZero && !colorCodeToLabel.has(noZero)) colorCodeToLabel.set(noZero, cleanLbl);
    if (digitsOnly.length >= 10) {
      const prefix4 = digitsOnly.padStart(12, '0').slice(0, 4);
      if (!colorCodeToLabel.has(prefix4)) colorCodeToLabel.set(prefix4, cleanLbl);
    } else if (digitsOnly.length <= 4) {
      const pad4 = digitsOnly.padStart(4, '0');
      if (!colorCodeToLabel.has(pad4)) colorCodeToLabel.set(pad4, cleanLbl);
    }
  };
  for (const ref of refRows) {
    if (ref.key && !refByKey.has(ref.key)) refByKey.set(ref.key, ref);
    if (ref.styleNumber && !refByStyle.has(ref.styleNumber)) {
      refByStyle.set(ref.styleNumber, ref);
    }
    const normM = ref.model.trim().toLowerCase().replace(/\s+/g, ' ');
    if (normM && !refByModel.has(normM)) refByModel.set(normM, ref);
    if (ref.colorCode) {
      registerColorCodeLabel(ref.rawColorCode || ref.colorCode, ref.colorCode);
    }
  }
  for (const o of orders) {
    if (o.colorCode && o.colorName) {
      registerColorCodeLabel(o.colorCode, o.colorName);
    }
  }

  // Deduce context metadata
  const detectedSeasons = new Set<string>();
  const retailersSet = new Set<string>();
  const deliveriesSet = new Set<string>();
  for (const o of orders) {
    if (o.season) detectedSeasons.add(o.season.toUpperCase());
    if (o.retailer && o.retailer !== '—') retailersSet.add(o.retailer.trim());
    if (o.drop && o.drop.trim() && o.drop !== '—') deliveriesSet.add(o.drop.trim());
  }
  const soStores = new Set<string>();
  for (const so of sellOutRows) {
    if (so.season) detectedSeasons.add(so.season.toUpperCase());
    if (so.store) soStores.add(so.store);
  }

  const season =
    detectedSeasons.size > 0
      ? [...detectedSeasons].join(' / ')
      : lang === 'en'
        ? 'FW27 (deduced from collection)'
        : lang === 'ru'
          ? 'FW27 (из коллекции)'
          : 'FW27 (dedotta da collezione)';
  const storeCluster =
    soStores.size > 0
      ? [...soStores].slice(0, 3).join(', ')
      : retailersSet.size > 0
        ? [...retailersSet].slice(0, 2).join(', ')
        : lang === 'en'
          ? 'Not specified'
          : lang === 'ru'
            ? 'Не указан'
            : 'Non specificato';
  const hasDeliveryCalendar = deliveriesSet.size > 1;
  const deliveryCalendarNote = hasDeliveryCalendar
    ? [...deliveriesSet].join(', ')
    : lang === 'en'
      ? 'Unknown (colors evaluated on full order)'
      : lang === 'ru'
        ? 'Не известен (цвета оцениваются по всему заказу)'
        : 'Non noto (valuta i colori sull’intero ordine)';

  // Build normalized draft order items
  interface EnrichedOrderItem {
    idx: number;
    styleNumber: string;
    styleName: string;
    colorName: string;
    colorFamily: string;
    colorKind: 'continuativo' | 'moda' | 'metalli';
    colorMappingRule: string;
    category: BlueprintCategory;
    isTwinSet: boolean;
    isFootwear: boolean;
    isCeremony: boolean;
    fit: 'oversize' | 'slim' | 'regular';
    deliveryScope: string;
    units: number;
    costEur: number;
    retailEur: number | null;
    unitCost: number;
    unitRetail: number | null;
    sizeBuckets: Record<string, {scale: 'IT' | 'FOOTWEAR' | 'TU'; units: number}>;
    priceTier: 'Entry' | 'Core' | 'Top' | null;
  }

  const enrichedOrders: EnrichedOrderItem[] = [];
  const anomalousSizesSet = new Set<string>();
  const skuOccurrenceCounter = new Map<string, number>();
  let zeroPriceRows = 0;
  let orderUnitsTotal = 0;
  let orderCostTotal = 0;
  let orderRetailPresentRows = 0;
  let orderRetailTotal = 0;

  const orderUnitRetailByKey = new Map<string, number>();
  const orderUnitRetailByStyle = new Map<string, number>();
  const orderUnitRetailByModel = new Map<string, number>();
  for (const o of orders) {
    if (typeof o.retailValue === 'number' && o.retailValue > 0 && o.units > 0) {
      const uRet = o.retailValue / o.units;
      const stNum = (o.styleNumber || o.rawStyleNumber || '').trim();
      const colDigits = (o.colorCode || o.altColorCode || '').trim();
      const stNm = (o.styleName || '').trim().toLowerCase().replace(/\s+/g, ' ');
      if (stNum && colDigits) {
        const k = `${stNum}|${colDigits}`;
        if (!orderUnitRetailByKey.has(k)) orderUnitRetailByKey.set(k, uRet);
      }
      if (stNum && !orderUnitRetailByStyle.has(stNum)) {
        orderUnitRetailByStyle.set(stNum, uRet);
      }
      if (stNm && !orderUnitRetailByModel.has(stNm)) {
        orderUnitRetailByModel.set(stNm, uRet);
      }
    }
  }

  orders.forEach((o, idx) => {
    const ref = refByKey.get(o.key) ?? refByStyle.get(o.styleNumber);
    const styleName = (o.styleName || ref?.model || o.styleNumber || 'SKU').trim();
    const styleNumber = (o.styleNumber || o.rawStyleNumber || ref?.styleNumber || '—').trim();
    const colorName = (o.colorName || ref?.colorCode || o.colorCode || 'Unico').trim();

    if (o.value <= 0 && o.units > 0) zeroPriceRows++;

    const cls = classifyBlueprintCategory({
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

    const colorNorm = normalizeBlueprintColor(colorName, colorOverrides, colorCodeToLabel);
    const skuKey = `${styleNumber.toLowerCase()}|${colorName.toLowerCase()}`;
    skuOccurrenceCounter.set(skuKey, (skuOccurrenceCounter.get(skuKey) ?? 0) + 1);

    const sizeBuckets: Record<string, {scale: 'IT' | 'FOOTWEAR' | 'TU'; units: number}> = {};
    if (o.sizeUnits && Object.keys(o.sizeUnits).length > 0) {
      for (const [rawSz, qty] of Object.entries(o.sizeUnits)) {
        if (qty <= 0) continue;
        const norm = normalizeOrderSizeForBlueprint(rawSz, cls.isFootwear);
        if (norm.isAnomalous) anomalousSizesSet.add(rawSz);
        const bKey = `${norm.scale}::${norm.size}`;
        const prev = sizeBuckets[bKey] ?? {scale: norm.scale, units: 0};
        prev.units += qty;
        sizeBuckets[bKey] = prev;
      }
    }

    let rVal = typeof o.retailValue === 'number' && o.retailValue > 0 ? o.retailValue : null;
    if (rVal === null && o.units > 0) {
      const stNumRaw = (o.styleNumber || o.rawStyleNumber || '').trim();
      const colDigitsRaw = (o.colorCode || o.altColorCode || '').trim();
      const stNmLower = styleName.toLowerCase().replace(/\s+/g, ' ');
      const unitR =
        (stNumRaw && colDigitsRaw ? orderUnitRetailByKey.get(`${stNumRaw}|${colDigitsRaw}`) : undefined) ??
        (stNumRaw ? orderUnitRetailByStyle.get(stNumRaw) : undefined) ??
        (stNmLower ? orderUnitRetailByModel.get(stNmLower) : undefined);
      if (unitR && unitR > 0) {
        rVal = unitR * o.units;
      }
    }
    if (rVal !== null) {
      orderRetailPresentRows++;
      orderRetailTotal += rVal;
    }

    orderUnitsTotal += o.units;
    orderCostTotal += o.value;

    enrichedOrders.push({
      idx,
      styleNumber,
      styleName,
      colorName,
      colorFamily: colorNorm.family,
      colorKind: colorNorm.kind,
      colorMappingRule: colorNorm.mappingRule,
      category: cls.category,
      isTwinSet: cls.isTwinSet,
      isFootwear: cls.isFootwear,
      isCeremony: cls.isCeremony,
      fit: cls.fit,
      deliveryScope: o.drop && o.drop.trim() && o.drop !== '—' ? o.drop.trim() : 'Ordine Unico',
      units: o.units,
      costEur: o.value,
      retailEur: rVal,
      unitCost: o.units > 0 ? o.value / o.units : 0,
      unitRetail: rVal !== null && o.units > 0 ? rVal / o.units : null,
      sizeBuckets,
      priceTier: null,
    });
  });

  const duplicateSkuCount = [...skuOccurrenceCounter.values()].filter((c) => c > 1).length;
  const orderHasRetail = orderRetailPresentRows > 0 && orderRetailTotal > 0;
  const toVerifyProductsMap = new Map<
    string,
    {styleNumber: string; styleName: string; units: number; costEur: number}
  >();
  let unclassifiedUnits = 0;
  for (const item of enrichedOrders) {
    if (item.category === 'DA VERIFICARE') {
      unclassifiedUnits += item.units;
      const k = `${item.styleNumber}|${item.styleName}`;
      const prev = toVerifyProductsMap.get(k) ?? {
        styleNumber: item.styleNumber,
        styleName: item.styleName,
        units: 0,
        costEur: 0,
      };
      prev.units += item.units;
      prev.costEur += item.costEur;
      toVerifyProductsMap.set(k, prev);
    }
  }
  const unclassifiedPct = orderUnitsTotal > 0 ? (unclassifiedUnits / orderUnitsTotal) * 100 : 0;

  // Build normalized Historical Sell-Out items
  interface EnrichedSellOutItem {
    modelFit: string;
    styleDigits: string;
    category: BlueprintCategory;
    isTwinSet: boolean;
    isFootwear: boolean;
    colorFamily: string;
    colorKind: 'continuativo' | 'moda' | 'metalli';
    size: string;
    scale: 'IT' | 'FOOTWEAR' | 'TU';
    purchased: number;
    soldFullPrice: number;
    retailPrice: number | null;
    retailValue: number | null;
    saleWeek: number | null;
    isStOver100: boolean;
    rawSt: number | null;
    isStockout: boolean;
    priorityHigh8w: boolean;
    expectedDemand: number;
  }

  let soHasPurchasedCol = false;
  let soHasStockFallback = false;
  let soRetailPresent = false;
  let soWeekPresent = false;
  let soTotalPurchasedAll = 0;
  let soTotalSoldAll = 0;
  let stOver100Count = 0;
  let stOver100Units = 0;

  const validSellOutItems: EnrichedSellOutItem[] = [];
  const rawOrderByStyle = new Map<string, EnrichedOrderItem>();
  const rawOrderByModel = new Map<string, EnrichedOrderItem>();
  for (const item of enrichedOrders) {
    if (item.styleNumber && item.styleNumber !== '—' && !rawOrderByStyle.has(item.styleNumber)) {
      rawOrderByStyle.set(item.styleNumber, item);
    }
    const nm = item.styleName.toLowerCase().replace(/\s+/g, ' ');
    if (nm && !rawOrderByModel.has(nm)) rawOrderByModel.set(nm, item);
  }

  for (const so of sellOutRows) {
    const mfTrim = so.modelFit.trim();
    const mfDigits = mfTrim.replace(/\D/g, '').replace(/^0+/, '');
    const mfLower = mfTrim.toLowerCase().replace(/\s+/g, ' ');
    const matchedOrder =
      (mfDigits ? rawOrderByStyle.get(mfDigits) : undefined) ??
      (mfLower ? rawOrderByModel.get(mfLower) : undefined);
    const matchedRef =
      (mfDigits ? refByStyle.get(mfDigits) : undefined) ??
      (mfLower ? refByModel.get(mfLower) : undefined);

    const cls = classifyBlueprintCategory({
      explicitMacro: matchedRef?.macroAnalisi,
      explicitSub: matchedRef?.sottogruppo,
      styleNumber: mfDigits || matchedRef?.styleNumber || matchedOrder?.styleNumber,
      styleName: mfTrim || matchedRef?.model || matchedOrder?.styleName,
      specifica: matchedRef?.specifica || so.category,
      category: so.category || matchedRef?.specifica,
      isAccessory: matchedRef?.isAccessory,
    });

    const colorNorm = normalizeBlueprintColor(so.color, colorOverrides, colorCodeToLabel);
    const sizeNorm = so.size
      ? normalizeOrderSizeForBlueprint(so.size, cls.isFootwear)
      : {scale: 'IT' as const, size: '', isAnomalous: false};

    const purchasedRaw = Math.max(0, so.purchased);
    const stockRaw = Math.max(0, so.stock);
    const baseUnits = purchasedRaw > 0 ? purchasedRaw : stockRaw > 0 ? stockRaw : 0;
    if (purchasedRaw > 0) soHasPurchasedCol = true;
    else if (stockRaw > 0) soHasStockFallback = true;

    const soldFP = Math.max(0, so.soldFullPrice ?? so.sold);
    soTotalPurchasedAll += baseUnits;
    soTotalSoldAll += soldFP;

    const rawSt = baseUnits > 0 ? soldFP / baseUnits : null;
    const isStOver100 = rawSt !== null && rawSt > 1.0001;
    if (isStOver100) {
      stOver100Count++;
      stOver100Units += soldFP;
      // Exclude ST% > 100% cells from decision calculations per Blueprint Rule 3!
      continue;
    }

    if (so.retailPrice && so.retailPrice > 0) soRetailPresent = true;
    if (so.saleWeek && so.saleWeek > 0) soWeekPresent = true;

    const isStockout = rawSt !== null && rawSt >= 0.8 && baseUnits >= 10;
    const priorityHigh8w = isStockout && Boolean(so.saleWeek && so.saleWeek <= 8);
    // Expected demand: soldFP * (1 + 0% growth), and × 1.15 ASSUMPTION only for stockout cells
    const expectedDemand = isStockout ? soldFP * 1.15 : soldFP;

    validSellOutItems.push({
      modelFit: mfTrim,
      styleDigits: mfDigits,
      category: cls.category,
      isTwinSet: cls.isTwinSet,
      isFootwear: cls.isFootwear,
      colorFamily: colorNorm.family,
      colorKind: colorNorm.kind,
      size: sizeNorm.size,
      scale: sizeNorm.scale,
      purchased: baseUnits,
      soldFullPrice: soldFP,
      retailPrice: so.retailPrice ?? null,
      retailValue: so.retailPrice ? so.retailPrice * soldFP : null,
      saleWeek: so.saleWeek ?? null,
      isStOver100: false,
      rawSt,
      isStockout,
      priorityHigh8w,
      expectedDemand,
    });
  }

  const hasSellOut = sellOutRows.length > 0 && validSellOutItems.length > 0;
  const sellOutBaseUsed: 'purchased' | 'stock' | 'none' = soHasPurchasedCol
    ? 'purchased'
    : soHasStockFallback
      ? 'stock'
      : 'none';
  const validPurchasedTotal = validSellOutItems.reduce((s, r) => s + r.purchased, 0);
  const validSoldTotal = validSellOutItems.reduce((s, r) => s + r.soldFullPrice, 0);
  const validExpectedDemandTotal = validSellOutItems.reduce((s, r) => s + r.expectedDemand, 0);
  const overallImplicitSt =
    hasSellOut && orderUnitsTotal > 0 ? validExpectedDemandTotal / orderUnitsTotal : null;

  // Value Base determination (Retail when both files provide retail, order-only Retail when Sell-Out lacks retail, else Cost fallback)
  const canUseRetailWeights = orderHasRetail && (!hasSellOut || soRetailPresent);
  const valueBaseMode: 'retail' | 'cost_fallback' = canUseRetailWeights ? 'retail' : 'cost_fallback';
  const valueBaseLabel =
    valueBaseMode === 'retail'
      ? lang === 'en'
        ? 'RETAIL (both files have retail price; OTB & constraints at COST)'
        : lang === 'ru'
          ? 'RETAIL (розничные цены в обоих файлах; OTB в себестоимости)'
          : 'RETAIL per pesi/fasce (entrambi i file); budget OTB e impatti a COSTO'
      : orderHasRetail
        ? lang === 'en'
          ? 'RETAIL on Draft Order (OTB at COST); Sell-Out lacks Retail (unit-based history)'
          : lang === 'ru'
            ? 'RETAIL по заказу (OTB по себестоимости); в Sell-Out нет Retail (история в шт.)'
            : 'RETAIL su Ordine (budget OTB a COSTO); Sell-Out privo di Retail (storico a unità)'
        : lang === 'en'
          ? 'COST (wholesale) — Retail column missing in Draft Order'
          : lang === 'ru'
            ? 'COST (опт) — отсутствует колонка Retail в проекте заказа'
            : 'COSTO (wholesale) — colonna Retail assente su Ordine (nessuna stima applicata)';

  // Anomalies check (Blocking vs Secondary)
  const blockingAnomalies: string[] = [];
  const otherAnomalies: string[] = [];

  if (sellOutRows.length === 0) {
    blockingAnomalies.push(
      lang === 'en'
        ? 'BLOCKING: Historical Full-Price Sell-Out dataset missing — ST%, expected demand, relative indices, and historical price tiers cannot be calculated; structural analysis of the draft order proceeds.'
        : lang === 'ru'
          ? 'БЛОКИРУЮЩАЯ АНОМАЛИЯ: отсутствует файл исторического Sell-Out PP — ST%, ожидаемый спрос и ценовые сегменты не рассчитываются; выполнен структурный анализ заказа.'
          : 'ANOMALIA BLOCCANTE: dataset Sell-Out storico a prezzo pieno mancante — ST% implicito, domanda attesa e fasce storiche NON CALCOLABILI; eseguita l’analisi strutturale sulla bozza ordine.',
    );
  }
  if (unclassifiedPct > 10) {
    blockingAnomalies.push(
      lang === 'en'
        ? `BLOCKING: "To verify" category affects ${unclassifiedPct.toFixed(1)}% of units (>10% threshold).`
        : lang === 'ru'
          ? `БЛОКИРУЮЩАЯ АНОМАЛИЯ: категория «На проверку» составляет ${unclassifiedPct.toFixed(1)}% единиц (>10%).`
          : `ANOMALIA BLOCCANTE: prodotti "Da verificare" pari al ${fmtPctIt(unclassifiedPct)} delle unità (>10%).`,
    );
  } else if (unclassifiedPct > 5) {
    otherAnomalies.push(
      lang === 'en'
        ? `PARTIAL ANALYSIS: "To verify" category exceeds 5% (${unclassifiedPct.toFixed(1)}% of units).`
        : lang === 'ru'
          ? `ЧАСТИЧНЫЙ АНАЛИЗ: доля «На проверку» > 5% (${unclassifiedPct.toFixed(1)}%).`
          : `ANALISI PARZIALE: quota "Da verificare" superiore al 5% (${fmtPctIt(unclassifiedPct)} delle unità).`,
    );
  }
  if (stOver100Count > 0) {
    const pctOver100 = soTotalSoldAll > 0 ? (stOver100Units / soTotalSoldAll) * 100 : 0;
    const msg =
      lang === 'en'
        ? `ST% > 100% database anomaly in ${stOver100Count} sell-out rows (${stOver100Units} pcs, ${pctOver100.toFixed(1)}%) — excluded from target decisions.`
        : lang === 'ru'
          ? `Аномалия базы Sell-Out (ST% > 100%) в ${stOver100Count} строках (${stOver100Units} шт.) — исключены из расчёта целей.`
          : `Anomalia base dati ST% > 100% rilevata su ${stOver100Count} righe (${stOver100Units} pz, ${fmtPctIt(pctOver100)}) — escluse dalle decisioni.`;
    if (pctOver100 > 10) blockingAnomalies.push(msg);
    else otherAnomalies.push(msg);
  }
  if (zeroPriceRows > 0) {
    otherAnomalies.push(
      lang === 'en'
        ? `${zeroPriceRows} order rows have zero wholesale value.`
        : lang === 'ru'
          ? `${zeroPriceRows} строк заказа имеют нулевую закупочную цену.`
          : `${zeroPriceRows} righe della bozza ordine presentano valore a costo pari a zero.`,
    );
  }
  if (duplicateSkuCount > 0) {
    otherAnomalies.push(
      lang === 'en'
        ? `${duplicateSkuCount} style-color combinations appear across multiple rows/files (aggregated by SKU).`
        : lang === 'ru'
          ? `${duplicateSkuCount} комбинаций модель-цвет встречаются в нескольких строках/файлах (агрегированы).`
          : `${duplicateSkuCount} combinazioni modello-colore presenti su più righe/file (aggregate per SKU).`,
    );
  }
  if (anomalousSizesSet.size > 0) {
    otherAnomalies.push(
      lang === 'en'
        ? `Non-standard sizes detected: ${[...anomalousSizesSet].slice(0, 8).join(', ')}.`
        : lang === 'ru'
          ? `Обнаружены нестандартные размеры: ${[...anomalousSizesSet].slice(0, 8).join(', ')}.`
          : `Taglie fuori scala standard IT 38-50 rilevate: ${[...anomalousSizesSet].slice(0, 8).join(', ')}.`,
    );
  }
  if (!orderHasRetail) {
    otherAnomalies.push(
      lang === 'en'
        ? 'Missing column: Retail Price absent in Draft Order — retail architecture metrics non-computable.'
        : lang === 'ru'
          ? 'Отсутствует колонка: Retail-цена не найдена в проекте заказа — ценовая архитектура не рассчитывается.'
          : 'NON CALCOLABILE (Retail): manca colonna Prezzo Retail nella bozza ordine; pesi e simulazione espressi a Costo.',
    );
  }
  if (hasSellOut && !soRetailPresent) {
    otherAnomalies.push(
      lang === 'en'
        ? 'Missing column: Retail Price absent in Sell-Out file — historical Entry/Core/Top tertiles non-computable.'
        : lang === 'ru'
          ? 'Отсутствует колонка: Retail-цена не найдена в Sell-Out — исторические ценовые терцили не рассчитываются.'
          : 'NON CALCOLABILE (Fasce storiche): manca colonna Prezzo Retail nel file Sell-Out.',
    );
  }

  // ==================== PILLAR 1: CATEGORIES ====================
  const CATEGORY_ORDER: BlueprintCategory[] = [
    'TOPS',
    'BOTTOMS',
    'CAPISPALLA/GIACCHE',
    'INTERI',
    'ACCESSORI',
    'DA VERIFICARE',
  ];

  const catOrdMap = new Map<
    BlueprintCategory,
    {units: number; cost: number; retail: number; hasRetail: boolean}
  >();
  const catHistMap = new Map<
    BlueprintCategory,
    {purchased: number; sold: number; value: number; expectedDemand: number; hasStockout: boolean}
  >();
  for (const cat of CATEGORY_ORDER) {
    catOrdMap.set(cat, {units: 0, cost: 0, retail: 0, hasRetail: false});
    catHistMap.set(cat, {purchased: 0, sold: 0, value: 0, expectedDemand: 0, hasStockout: false});
  }

  let ceremonyUnits = 0;
  let ceremonyCost = 0;
  for (const item of enrichedOrders) {
    const b = catOrdMap.get(item.category)!;
    b.units += item.units;
    b.cost += item.costEur;
    if (item.retailEur !== null) {
      b.retail += item.retailEur;
      b.hasRetail = true;
    }
    if (item.isCeremony) {
      ceremonyUnits += item.units;
      ceremonyCost += item.costEur;
    }
  }
  for (const so of validSellOutItems) {
    const h = catHistMap.get(so.category)!;
    h.purchased += so.purchased;
    h.sold += so.soldFullPrice;
    h.value +=
      valueBaseMode === 'retail' && so.retailValue !== null ? so.retailValue : so.soldFullPrice;
    h.expectedDemand += so.expectedDemand;
    if (so.isStockout) h.hasStockout = true;
  }

  const totalHistValueWeight = [...catHistMap.values()].reduce((s, h) => s + h.value, 0);
  const orderWeightDenom = orderHasRetail ? orderRetailTotal : orderCostTotal;

  const categoryRows: BlueprintCategoryRow[] = CATEGORY_ORDER.map((cat) => {
    const ord = catOrdMap.get(cat)!;
    const hist = catHistMap.get(cat)!;
    const orderValForShare =
      orderHasRetail && ord.hasRetail ? ord.retail : ord.cost;
    const orderSharePct = orderWeightDenom > 0 ? (orderValForShare / orderWeightDenom) * 100 : 0;
    const histSharePct =
      hasSellOut && totalHistValueWeight > 0 ? (hist.value / totalHistValueWeight) * 100 : null;
    const histStPct = hist.purchased > 0 ? (hist.sold / hist.purchased) * 100 : null;
    const implicitStPct =
      hasSellOut && ord.units > 0 && hist.expectedDemand > 0
        ? (hist.expectedDemand / ord.units) * 100
        : hasSellOut && ord.units > 0 && hist.sold === 0
          ? 0
          : null;
    const relativeIndex =
      implicitStPct !== null && overallImplicitSt && overallImplicitSt > 0
        ? implicitStPct / (overallImplicitSt * 100)
        : null;
    const objectiveUnits =
      hasSellOut && overallImplicitSt && overallImplicitSt > 0 && hist.expectedDemand > 0
        ? Math.round(hist.expectedDemand / overallImplicitSt)
        : null;

    let status: BlueprintStatus = 'na';
    if (histSharePct !== null) {
      if (histSharePct < 5 && orderSharePct < 5) {
        const relDelta = histSharePct > 0 ? (orderSharePct - histSharePct) / histSharePct : 0;
        status = relDelta > 0.3 ? 'over' : relDelta < -0.3 ? 'under' : 'ok';
      } else {
        const dPp = orderSharePct - histSharePct;
        status = dPp > 3 ? 'over' : dPp < -3 ? 'under' : 'ok';
      }
    }
    const confidence = getBlueprintConfidence(hist.purchased);

    return {
      category: cat,
      histPurchased: hist.purchased,
      histSold: hist.sold,
      histStPct,
      histValue: hist.value,
      histSharePct,
      orderUnits: ord.units,
      orderCost: ord.cost,
      orderRetail: ord.hasRetail ? ord.retail : null,
      orderSharePct,
      expectedDemand: hist.expectedDemand,
      implicitStPct,
      relativeIndex,
      objectiveUnits,
      status,
      confidence,
      hasStockoutCensor: hist.hasStockout,
    };
  }).filter((r) => r.orderUnits > 0 || r.histPurchased > 0 || r.category !== 'DA VERIFICARE');

  const ceremonyPct = orderCostTotal > 0 ? (ceremonyCost / orderCostTotal) * 100 : 0;
  const ceremonyRiskNote =
    ceremonyUnits > 0 && ceremonyPct > 12
      ? lang === 'en'
        ? `Ceremony / evening items account for ${fmtPctIt(ceremonyPct)} of order cost (${ceremonyUnits} pcs, ${fmtEurIt(ceremonyCost)}) — high markdown risk per DNA.`
        : lang === 'ru'
          ? `Вечерняя/церемониальная группа занимает ${fmtPctIt(ceremonyPct)} бюджета (${ceremonyUnits} шт., ${fmtEurIt(ceremonyCost)}) — высокий риск остатков.`
          : `Occasione / cerimonia al ${fmtPctIt(ceremonyPct)} del budget a costo (${ceremonyUnits} pz, ${fmtEurIt(ceremonyCost)}): dimensionare con prudenza per rischio invenduto.`
      : null;

  // Build model-level index for top 10 & action engine
  const histByModel = new Map<
    string,
    {purchased: number; sold: number; expectedDemand: number; hasStockout: boolean}
  >();
  for (const so of validSellOutItems) {
    const keys = [
      so.styleDigits,
      so.modelFit.toLowerCase().replace(/\s+/g, ' '),
    ].filter(Boolean);
    for (const k of keys) {
      const prev = histByModel.get(k) ?? {
        purchased: 0,
        sold: 0,
        expectedDemand: 0,
        hasStockout: false,
      };
      prev.purchased += so.purchased;
      prev.sold += so.soldFullPrice;
      prev.expectedDemand += so.expectedDemand;
      if (so.isStockout) prev.hasStockout = true;
      histByModel.set(k, prev);
    }
  }

  const orderModelMap = new Map<
    string,
    {
      styleNumber: string;
      styleName: string;
      colorName: string;
      category: BlueprintCategory;
      units: number;
      costEur: number;
      retailEur: number | null;
      colorKind: 'continuativo' | 'moda' | 'metalli';
      colorFamily: string;
    }
  >();
  for (const item of enrichedOrders) {
    const mk = `${item.styleNumber.toLowerCase()}|${item.styleName.toLowerCase()}`;
    const prev = orderModelMap.get(mk);
    if (prev) {
      prev.units += item.units;
      prev.costEur += item.costEur;
      if (item.retailEur !== null) {
        prev.retailEur = (prev.retailEur ?? 0) + item.retailEur;
      }
    } else {
      orderModelMap.set(mk, {
        styleNumber: item.styleNumber,
        styleName: item.styleName,
        colorName: item.colorName,
        category: item.category,
        units: item.units,
        costEur: item.costEur,
        retailEur: item.retailEur,
        colorKind: item.colorKind,
        colorFamily: item.colorFamily,
      });
    }
  }

  const allModelImpacts: BlueprintTopModelImpact[] = [...orderModelMap.values()]
    .map((m) => {
      const h =
        histByModel.get(m.styleNumber.replace(/^0+/, '')) ??
        histByModel.get(m.styleName.toLowerCase().replace(/\s+/g, ' '));
      const catRow = categoryRows.find((c) => c.category === m.category);
      const histStPct = h && h.purchased > 0 ? (h.sold / h.purchased) * 100 : null;
      const implicitStPct =
        h && m.units > 0
          ? (h.expectedDemand / m.units) * 100
          : catRow?.implicitStPct ?? null;
      const relativeIndex =
        implicitStPct !== null && overallImplicitSt && overallImplicitSt > 0
          ? implicitStPct / (overallImplicitSt * 100)
          : null;
      const confidence = h ? getBlueprintConfidence(h.purchased) : catRow?.confidence ?? 'low';
      const note = !h
        ? lang === 'en'
          ? 'New style (analogy)'
          : lang === 'ru'
            ? 'Новая модель (аналогия)'
            : 'Nuovo senza storico (analogia)'
        : h.hasStockout
          ? lang === 'en'
            ? 'Hist. stockout >=80%'
            : lang === 'ru'
              ? 'Дефицит >=80%'
              : 'Rottura storica >=80%'
          : relativeIndex !== null && relativeIndex < 0.8
            ? lang === 'en'
              ? 'Over-bought index'
              : lang === 'ru'
                ? 'Избыток (индекс <0,80)'
                : 'Indice <0,80 sovra-acquisto'
            : relativeIndex !== null && relativeIndex > 1.2
              ? lang === 'en'
                ? 'Under-bought index'
                : lang === 'ru'
                  ? 'Дефицит (индекс >1,20)'
                  : 'Indice >1,20 sotto-acquisto'
              : 'In linea';
      return {
        styleNumber: m.styleNumber,
        styleName: m.styleName,
        colorName: m.colorName,
        category: m.category,
        units: m.units,
        costEur: m.costEur,
        retailEur: m.retailEur,
        histStPct,
        implicitStPct,
        relativeIndex,
        confidence,
        note,
      };
    })
    .sort((a, b) => b.costEur - a.costEur);

  // ==================== PILLAR 2: TOPS : BOTTOMS (EXACT 1,67:1 RULE) ====================
  // Outerwear ALWAYS excluded from Tops/Bottoms!
  let topsUnits = 0;
  let bottomsUnits = 0;
  let twinSetUnits = 0;
  let topsValue = 0;
  let bottomsValue = 0;
  let outerwearUnits = 0;
  let outerwearCost = 0;

  for (const item of enrichedOrders) {
    const val = orderHasRetail && item.retailEur !== null ? item.retailEur : item.costEur;
    if (item.category === 'TOPS') {
      topsUnits += item.units;
      topsValue += val;
      if (item.isTwinSet) twinSetUnits += item.units;
    } else if (item.category === 'BOTTOMS') {
      bottomsUnits += item.units;
      bottomsValue += val;
    } else if (item.category === 'CAPISPALLA/GIACCHE') {
      outerwearUnits += item.units;
      outerwearCost += item.costEur;
    }
  }

  let histTopsPurchased = 0;
  let histBottomsPurchased = 0;
  let histTopsDemand = 0;
  let histBottomsDemand = 0;
  let histTopsVal = 0;
  let histBottomsVal = 0;

  for (const so of validSellOutItems) {
    const v =
      valueBaseMode === 'retail' && so.retailValue !== null
        ? so.retailValue
        : so.expectedDemand;
    if (so.category === 'TOPS') {
      histTopsPurchased += so.purchased;
      histTopsDemand += so.expectedDemand;
      histTopsVal += v;
    } else if (so.category === 'BOTTOMS') {
      histBottomsPurchased += so.purchased;
      histBottomsDemand += so.expectedDemand;
      histBottomsVal += v;
    }
  }

  const histTbPurchased = histTopsPurchased + histBottomsPurchased;
  const histConfidence = getBlueprintConfidence(histTbPurchased);
  const histUnitsRatio =
    hasSellOut && histBottomsDemand > 0 ? histTopsDemand / histBottomsDemand : null;
  const histValueRatio =
    hasSellOut && histBottomsVal > 0 ? histTopsVal / histBottomsVal : null;

  const benchmarkRatio = 1.67;
  const histWeight =
    histConfidence === 'high' ? 0.5 : histConfidence === 'medium' ? 0.25 : 0;
  const targetRatio =
    histUnitsRatio !== null && histWeight > 0
      ? (1 - histWeight) * benchmarkRatio + histWeight * histUnitsRatio
      : benchmarkRatio;

  const orderUnitsRatioVarA = bottomsUnits > 0 ? topsUnits / bottomsUnits : null;
  const orderUnitsRatioVarB =
    bottomsUnits > 0 ? (topsUnits + twinSetUnits) / bottomsUnits : null;
  const orderValueRatio = bottomsValue > 0 ? topsValue / bottomsValue : null;

  const judgeTbStatus = (
    ratio: number | null,
    ref: number,
  ): 'ok' | 'over_bottoms' | 'under_bottoms' | 'na' => {
    if (ratio === null) return 'na';
    if (ratio < ref - 0.15) return 'over_bottoms';
    if (ratio > ref + 0.15) return 'under_bottoms';
    return 'ok';
  };

  const statusVs167 = judgeTbStatus(orderUnitsRatioVarA, benchmarkRatio);
  const statusVsTarget = judgeTbStatus(orderUnitsRatioVarA, targetRatio);
  const valStatus = judgeTbStatus(orderValueRatio, targetRatio);
  const valueStatusNote =
    orderValueRatio !== null && valStatus !== statusVsTarget && statusVsTarget !== 'na'
      ? lang === 'en'
        ? `Units ratio (${fmtRatioIt(orderUnitsRatioVarA)}) and value ratio (${fmtRatioIt(orderValueRatio)}) diverge: units prevail for outfit pairing while value guides budget.`
        : lang === 'ru'
          ? `Соотношение в штуках (${fmtRatioIt(orderUnitsRatioVarA)}) и в стоимости (${fmtRatioIt(orderValueRatio)}) расходятся: приоритет у штук (логика комплекта), стоимость направляет бюджет.`
          : `Stato unità (${fmtRatioIt(orderUnitsRatioVarA)}) e valore (${fmtRatioIt(orderValueRatio)}) divergono: prevalgono le unità (logica abbinamento) e il valore guida il budget.`
      : null;

  let rebalanceSuggestion = '';
  if (statusVsTarget === 'ok') {
    rebalanceSuggestion =
      lang === 'en'
        ? 'Confirm current TOPS/BOTTOMS unit split (within ±0.15 of target ratio).'
        : lang === 'ru'
          ? 'Подтвердите текущее соотношение TOPS/BOTTOMS (в пределах ±0,15 от цели).'
          : 'Conferma l’equilibrio TOPS/BOTTOMS attuale (entro ±0,15 dal rapporto obiettivo).';
  } else if (statusVsTarget === 'over_bottoms' && bottomsUnits > 0) {
    // Either add tops or cut bottoms (keep budget-neutral pair note)
    const neededTops = Math.max(1, Math.ceil(bottomsUnits * targetRatio - topsUnits));
    const cutBottoms = Math.max(1, Math.ceil(bottomsUnits - topsUnits / targetRatio));
    rebalanceSuggestion =
      lang === 'en'
        ? `Increase TOPS by +${neededTops} pcs or cut ${cutBottoms} BOTTOMS pcs (shifting budget to Knitwear/Blouses) to restore ${fmtRatioIt(targetRatio)}.`
        : lang === 'ru'
          ? `Увеличьте TOPS на +${neededTops} шт. или сократите BOTTOMS на -${cutBottoms} шт. (перенос бюджета в трикотаж/блузы) для достижения ${fmtRatioIt(targetRatio)}.`
          : `Aumenta TOPS di +${neededTops} pz tagliando ${cutBottoms} pz su BOTTOMS a budget neutro per riportare il rapporto a ${fmtRatioIt(targetRatio)}.`;
  } else if (statusVsTarget === 'under_bottoms' && topsUnits > 0) {
    const neededBottoms = Math.max(1, Math.ceil(topsUnits / targetRatio - bottomsUnits));
    rebalanceSuggestion =
      lang === 'en'
        ? `Increase BOTTOMS by +${neededBottoms} pcs (trousers/skirts) funded by over-bought TOPS SKUs to bring ratio into target band.`
        : lang === 'ru'
          ? `Увеличьте BOTTOMS на +${neededBottoms} шт. (брюки/юбки) за счёт избыточных позиций TOPS.`
          : `Aumenta BOTTOMS di +${neededBottoms} pz (pantaloni/gonne) finanziati da tagli su TOPS per rientrare nel range obiettivo.`;
  } else {
    rebalanceSuggestion =
      lang === 'en'
        ? 'Insufficient TOPS or BOTTOMS units to compute exact rebalancing.'
        : lang === 'ru'
          ? 'Недостаточно позиций TOPS или BOTTOMS для расчёта ребалансировки.'
          : 'Dati TOPS o BOTTOMS mancanti nella bozza: impossibile calcolare il ribilanciamento.';
  }

  // ==================== PILLAR 3: SIZE CURVE PER CATEGORY (NOT AGGREGATED) ====================
  const sizeCategoriesList: Array<{key: string; title: string; scale: 'IT' | 'FOOTWEAR' | 'TU'}> = [
    {key: 'TOPS', title: 'TOPS', scale: 'IT'},
    {key: 'BOTTOMS', title: 'BOTTOMS', scale: 'IT'},
    {key: 'CAPISPALLA/GIACCHE', title: 'CAPISPALLA/GIACCHE', scale: 'IT'},
    {key: 'INTERI', title: 'INTERI', scale: 'IT'},
    {key: 'CALZATURE', title: 'CALZATURE', scale: 'FOOTWEAR'},
    {key: 'TU', title: lang === 'en' ? 'ONE SIZE (TU)' : lang === 'ru' ? 'ЕДИНЫЙ РАЗМЕР (TU)' : 'TAGLIA UNICA (TU)', scale: 'TU'},
  ];

  const stockoutsList: PmBlueprintReport['pillar3SizeCurve']['stockouts'] = [];
  const sizeSections: BlueprintSizeCategorySection[] = [];

  for (const sec of sizeCategoriesList) {
    const secOrders = enrichedOrders.filter((o) => {
      if (sec.key === 'CALZATURE') return o.isFootwear;
      const keys = Object.keys(o.sizeBuckets);
      const isTuOnly = keys.length > 0 && keys.every((k) => k.startsWith('TU::'));
      if (sec.key === 'TU') {
        return !o.isFootwear && isTuOnly;
      }
      if (o.isFootwear || isTuOnly) return false;
      return o.category === sec.key;
    });

    const secSellOut = validSellOutItems.filter((so) => {
      if (sec.key === 'CALZATURE') return so.isFootwear && so.scale === 'FOOTWEAR';
      if (sec.key === 'TU') {
        return so.category === 'ACCESSORI' && !so.isFootwear && so.scale === 'TU';
      }
      if (so.isFootwear) return false;
      return so.category === sec.key && so.scale === sec.scale;
    });

    const secSellOutUnsized =
      sec.key === 'TU'
        ? []
        : validSellOutItems.filter((so) => {
            if (sec.key === 'CALZATURE') return so.isFootwear && so.scale === 'TU';
            return !so.isFootwear && so.category === sec.key && so.scale === 'TU';
          });

    if (secOrders.length === 0 && secSellOut.length === 0 && secSellOutUnsized.length === 0) {
      continue;
    }

    const unsizedPurchasedSum = secSellOutUnsized.reduce((s, r) => s + r.purchased, 0);
    const unsizedSoldSum = secSellOutUnsized.reduce((s, r) => s + r.soldFullPrice, 0);
    const unsizedStockSum = Math.max(0, unsizedPurchasedSum - unsizedSoldSum);
    const sizedStockSum = secSellOut.reduce(
      (s, r) => s + Math.max(0, r.purchased - r.soldFullPrice),
      0,
    );
    const hasCollapsedUnsizedStock =
      unsizedStockSum > 0 && sizedStockSum === 0 && secSellOut.length > 0;

    const orderUnitsSec = secOrders.reduce((s, o) => s + o.units, 0);
    const orderCostSec = secOrders.reduce((s, o) => s + o.costEur, 0);
    const fitSummary = {oversize: 0, slim: 0, regular: 0};
    const orderBySize = new Map<string, number>();

    for (const o of secOrders) {
      fitSummary[o.fit] += o.units;
      for (const [bKey, bVal] of Object.entries(o.sizeBuckets)) {
        const [scalePart, szPart] = bKey.split('::');
        if (scalePart === sec.scale || (sec.scale === 'IT' && scalePart === 'IT')) {
          orderBySize.set(szPart, (orderBySize.get(szPart) ?? 0) + bVal.units);
        }
      }
    }

    const histBySize = new Map<
      string,
      {purchased: number; sold: number; expectedDemand: number; isStockout: boolean; priorityHigh8w: boolean}
    >();
    for (const so of secSellOut) {
      const sz = so.size || (sec.scale === 'TU' ? 'TU' : '');
      if (!sz) continue;
      const prev = histBySize.get(sz) ?? {
        purchased: 0,
        sold: 0,
        expectedDemand: 0,
        isStockout: false,
        priorityHigh8w: false,
      };
      prev.purchased += so.purchased;
      prev.sold += so.soldFullPrice;
      // Avoid 1.15x stockout uplift when unsold inventory is collapsed into Taglia U
      prev.expectedDemand += hasCollapsedUnsizedStock ? so.soldFullPrice : so.expectedDemand;
      if (!hasCollapsedUnsizedStock && so.isStockout) prev.isStockout = true;
      if (!hasCollapsedUnsizedStock && so.priorityHigh8w) prev.priorityHigh8w = true;
      histBySize.set(sz, prev);
    }

    const allSizes = new Set<string>([
      ...(sec.scale === 'IT' ? [...IT_APPAREL_SCALE] : []),
      ...orderBySize.keys(),
      ...histBySize.keys(),
    ]);
    const sortedSizes = [...allSizes].sort((a, b) => {
      const na = Number(a);
      const nb = Number(b);
      if (Number.isFinite(na) && Number.isFinite(nb)) return na - nb;
      return a.localeCompare(b);
    });

    const secOrdExplicitSum = [...orderBySize.values()].reduce((a, b) => a + b, 0);
    const secHistDemandSum = [...histBySize.values()].reduce((a, b) => a + b.expectedDemand, 0);
    const secHistSoldSum =
      [...histBySize.values()].reduce((a, b) => a + b.sold, 0) + unsizedSoldSum;
    const secHistPurchasedSum =
      [...histBySize.values()].reduce((a, b) => a + b.purchased, 0) + unsizedPurchasedSum;
    const histStTotalPct =
      secHistPurchasedSum > 0 ? (secHistSoldSum / secHistPurchasedSum) * 100 : null;
    const secImplicitTotal =
      secOrdExplicitSum > 0 && secHistDemandSum > 0 ? secHistDemandSum / secOrdExplicitSum : null;

    const rows: BlueprintSizeBucketRow[] = [];
    for (const sz of sortedSizes) {
      const oU = orderBySize.get(sz) ?? 0;
      const h = histBySize.get(sz);
      const hp = h?.purchased ?? 0;
      const hs = h?.sold ?? 0;
      const hd = h?.expectedDemand ?? 0;
      const rawHSt = hp > 0 ? (hs / hp) * 100 : null;
      const hSt = hasCollapsedUnsizedStock ? null : rawHSt;
      const isStockout =
        !hasCollapsedUnsizedStock && Boolean(h && hp >= 10 && rawHSt !== null && rawHSt >= 80);
      const priorityHigh8w = !hasCollapsedUnsizedStock && Boolean(h?.priorityHigh8w);
      if (isStockout) {
        stockoutsList.push({
          category: sec.title,
          size: sz,
          purchased: hp,
          sold: hs,
          stPct: rawHSt ?? 80,
          priorityHigh8w,
        });
      }
      const orderPct = secOrdExplicitSum > 0 ? (oU / secOrdExplicitSum) * 100 : 0;
      const targetPct = secHistDemandSum > 0 ? (hd / secHistDemandSum) * 100 : null;
      const deltaPp = targetPct !== null && secOrdExplicitSum > 0 ? orderPct - targetPct : null;
      const impSt = secHistDemandSum > 0 && oU > 0 ? (hd / oU) * 100 : null;
      const relIdx =
        impSt !== null && secImplicitTotal && secImplicitTotal > 0
          ? impSt / (secImplicitTotal * 100)
          : null;

      if (oU > 0 || hp > 0 || sec.scale === 'IT') {
        rows.push({
          size: sz,
          histPurchased: hp,
          histPurchasedKnown: !hasCollapsedUnsizedStock,
          histSold: hs,
          histStPct: hSt,
          isStockout,
          priorityHigh8w,
          targetCurvePct: targetPct,
          orderUnits: oU,
          orderPct,
          deltaPp,
          implicitStPct: impSt,
          relativeIndex: relIdx,
        });
      }
    }

    if (unsizedPurchasedSum > 0 || unsizedSoldSum > 0) {
      const unsizedSt =
        unsizedPurchasedSum > 0 ? (unsizedSoldSum / unsizedPurchasedSum) * 100 : null;
      rows.push({
        size:
          lang === 'en'
            ? 'Unsized (U)'
            : lang === 'ru'
              ? 'Без разм. (U)'
              : 'Non attrib. (U)',
        histPurchased: unsizedPurchasedSum,
        histPurchasedKnown: true,
        histSold: unsizedSoldSum,
        histStPct: unsizedSt,
        isStockout: false,
        priorityHigh8w: false,
        targetCurvePct: null,
        orderUnits: 0,
        orderPct: 0,
        deltaPp: null,
        implicitStPct: null,
        relativeIndex: null,
      });
    }

    const unsizedStockNote = hasCollapsedUnsizedStock
      ? lang === 'en'
        ? `POS note: per-size Sell-Out is split (${fmtNumIt(secHistSoldSum - unsizedSoldSum, 0)} pcs), while unsold stock (${fmtNumIt(unsizedStockSum, 0)} pcs) is grouped on code U (${fmtNumIt(unsizedPurchasedSum, 0)} purch. / ${fmtNumIt(unsizedSoldSum, 0)} sold). Per-size Purchased/ST% set to N/A; category total (${fmtNumIt(secHistPurchasedSum, 0)} / ${fmtNumIt(secHistSoldSum, 0)} · ${fmtPctIt(histStTotalPct)}) reconciles with §4.1.`
        : lang === 'ru'
          ? `Прим. POS: продажи разбиты по размерам (${fmtNumIt(secHistSoldSum - unsizedSoldSum, 0)} шт.), а непроданный остаток (${fmtNumIt(unsizedStockSum, 0)} шт.) объединён под кодом U (${fmtNumIt(unsizedPurchasedSum, 0)} зак. / ${fmtNumIt(unsizedSoldSum, 0)} прод.). Закупка/ST% по размерам — Н/Д; итог категории (${fmtNumIt(secHistPurchasedSum, 0)} / ${fmtNumIt(secHistSoldSum, 0)} · ${fmtPctIt(histStTotalPct)}) сверен с §4.1.`
          : `Nota dati Sell-Out: il file esplode il venduto per singola taglia (${fmtNumIt(secHistSoldSum - unsizedSoldSum, 0)} pz) e accorpa l’invenduto su codice U (${fmtNumIt(unsizedPurchasedSum, 0)} acq., ${fmtNumIt(unsizedStockSum, 0)} giac.). Acq. PP e ST% per singola taglia sono N/D per evitare falsi 100%; il totale categoria (${fmtNumIt(secHistPurchasedSum, 0)} / ${fmtNumIt(secHistSoldSum, 0)} · ${fmtPctIt(histStTotalPct)}) riconcilia con §4.1.`
      : unsizedPurchasedSum > 0
        ? lang === 'en'
          ? `Includes ${fmtNumIt(unsizedPurchasedSum, 0)} unsized (U) historical pcs (${fmtNumIt(unsizedSoldSum, 0)} sold) to reconcile with §4.1.`
          : lang === 'ru'
            ? `Включает ${fmtNumIt(unsizedPurchasedSum, 0)} шт. без размера U (${fmtNumIt(unsizedSoldSum, 0)} прод.) для сверки с §4.1.`
            : `Include ${fmtNumIt(unsizedPurchasedSum, 0)} pz storici su cod. U (${fmtNumIt(unsizedSoldSum, 0)} vend.) per riconciliazione con §4.1.`
        : null;

    sizeSections.push({
      sectionTitle: sec.title,
      categoryKey: sec.key,
      scaleType: sec.scale,
      orderUnits: orderUnitsSec,
      orderCost: orderCostSec,
      histSoldTotal: secHistSoldSum,
      histPurchasedTotal: secHistPurchasedSum,
      histStTotalPct,
      unsizedStockNote,
      hasExplicitOrderSizes: secOrdExplicitSum > 0,
      fitSummary,
      rows,
    });
  }

  // ==================== PILLAR 4: COLORS & PACKAGES / ORPHANS ====================
  const colorFamOrdMap = new Map<
    string,
    {
      kind: 'continuativo' | 'moda' | 'metalli';
      models: Set<string>;
      categories: Set<BlueprintCategory>;
      units: number;
      cost: number;
      retail: number;
      hasRetail: boolean;
    }
  >();
  const colorFamHistMap = new Map<
    string,
    {
      kind: 'continuativo' | 'moda' | 'metalli';
      purchased: number;
      sold: number;
      expectedDemand: number;
    }
  >();
  const mappingExamples: string[] = [];
  const mappingSeen = new Set<string>();

  for (const item of enrichedOrders) {
    if (!mappingSeen.has(item.colorMappingRule) && mappingExamples.length < 10) {
      mappingSeen.add(item.colorMappingRule);
      mappingExamples.push(item.colorMappingRule);
    }
    const prev = colorFamHistMap.get(item.colorFamily);
    void prev;
    const ordPrev = colorFamOrdMap.get(item.colorFamily) ?? {
      kind: item.colorKind,
      models: new Set<string>(),
      categories: new Set<BlueprintCategory>(),
      units: 0,
      cost: 0,
      retail: 0,
      hasRetail: false,
    };
    ordPrev.models.add(item.styleNumber || item.styleName);
    ordPrev.categories.add(item.category);
    ordPrev.units += item.units;
    ordPrev.cost += item.costEur;
    if (item.retailEur !== null) {
      ordPrev.retail += item.retailEur;
      ordPrev.hasRetail = true;
    }
    colorFamOrdMap.set(item.colorFamily, ordPrev);
  }

  for (const so of validSellOutItems) {
    const prev = colorFamHistMap.get(so.colorFamily) ?? {
      kind: so.colorKind,
      purchased: 0,
      sold: 0,
      expectedDemand: 0,
    };
    prev.purchased += so.purchased;
    prev.sold += so.soldFullPrice;
    prev.expectedDemand += so.expectedDemand;
    if (so.colorKind === 'moda' || so.colorKind === 'metalli') {
      prev.kind = so.colorKind;
    }
    colorFamHistMap.set(so.colorFamily, prev);
  }

  let continuativiCost = 0;
  let modaCost = 0;
  let metalliCost = 0;
  for (const [, val] of colorFamOrdMap.entries()) {
    if (val.kind === 'continuativo') continuativiCost += val.cost;
    else if (val.kind === 'moda') modaCost += val.cost;
    else metalliCost += val.cost;
  }
  const textileCostDenom = continuativiCost + modaCost;
  const continuativiPct = textileCostDenom > 0 ? (continuativiCost / textileCostDenom) * 100 : 0;
  const modaPct = textileCostDenom > 0 ? (modaCost / textileCostDenom) * 100 : 0;

  const totalHistColorVal = [...colorFamHistMap.values()].reduce((s, h) => s + h.sold, 0);
  const colorFamilies: BlueprintColorFamilyRow[] = [...new Set([
    ...colorFamOrdMap.keys(),
    ...colorFamHistMap.keys(),
  ])]
    .map((fam) => {
      const o = colorFamOrdMap.get(fam);
      const h = colorFamHistMap.get(fam);
      const kind = o?.kind ?? h?.kind ?? 'continuativo';
      const oCost = o?.cost ?? 0;
      const oUnits = o?.units ?? 0;
      const sharePct =
        kind === 'metalli'
          ? orderCostTotal > 0
            ? (oCost / orderCostTotal) * 100
            : 0
          : textileCostDenom > 0
            ? (oCost / textileCostDenom) * 100
            : 0;
      const hPur = h?.purchased ?? 0;
      const hSold = h?.sold ?? 0;
      const hSt = hPur > 0 ? (hSold / hPur) * 100 : null;
      const hShare = hasSellOut && totalHistColorVal > 0 ? (hSold / totalHistColorVal) * 100 : null;
      const impSt = hasSellOut && oUnits > 0 && h ? (h.expectedDemand / oUnits) * 100 : null;
      const relIdx =
        impSt !== null && overallImplicitSt && overallImplicitSt > 0
          ? impSt / (overallImplicitSt * 100)
          : null;
      let status: BlueprintStatus = 'na';
      if (hShare !== null && kind !== 'metalli') {
        const dPp = sharePct - hShare;
        status = Math.abs(dPp) <= 3 ? 'ok' : dPp > 3 ? 'over' : 'under';
      }
      return {
        family: fam,
        kind,
        histPurchased: hPur,
        histSold: hSold,
        histStPct: hSt,
        orderModels: o?.models.size ?? 0,
        orderCategories: o?.categories.size ?? 0,
        orderUnits: oUnits,
        orderCost: oCost,
        orderRetail: o?.hasRetail ? o.retail : null,
        orderSharePct: sharePct,
        implicitStPct: impSt,
        relativeIndex: relIdx,
        status,
        confidence: getBlueprintConfidence(hPur),
      };
    })
    .sort((a, b) => b.orderCost - a.orderCost);

  // Orphan Fashion Colors: within delivery scope (or full order if calendar missing),
  // appears in ONLY 1 model OR only in 1 apparel macro-category (e.g. only TOPS or only BOTTOMS)!
  const orphansList: BlueprintColorOrphan[] = [];
  const deliveryMap = new Map<string, EnrichedOrderItem[]>();
  for (const item of enrichedOrders) {
    if (item.colorKind !== 'moda') continue;
    const scope = hasDeliveryCalendar ? item.deliveryScope : 'Ordine Intero';
    const key = `${scope}||${item.colorFamily}`;
    const arr = deliveryMap.get(key) ?? [];
    arr.push(item);
    deliveryMap.set(key, arr);
  }
  const hasNeutralCompanionInScope = new Map<string, boolean>();
  for (const item of enrichedOrders) {
    if (item.colorKind === 'continuativo') {
      const scope = hasDeliveryCalendar ? item.deliveryScope : 'Ordine Intero';
      hasNeutralCompanionInScope.set(scope, true);
    }
  }

  for (const [scopeColKey, items] of deliveryMap.entries()) {
    const [deliveryScope, fam] = scopeColKey.split('||');
    const distinctModels = new Set(items.map((i) => i.styleNumber || i.styleName));
    const distinctMacroCats = new Set(items.map((i) => i.category));
    const apparelItems = items.filter((i) => i.category !== 'ACCESSORI');
    if (apparelItems.length === 0) continue;

    const isSingleModel = distinctModels.size <= 1;
    const isSingleMacro = distinctMacroCats.size <= 1;
    if (isSingleModel || isSingleMacro) {
      const hasNeutralMitigant = Boolean(hasNeutralCompanionInScope.get(deliveryScope));
      const reason = isSingleModel
        ? lang === 'en'
          ? 'Single model in accent color (no outfit pairing)'
          : lang === 'ru'
            ? 'Единственная модель в акцентном цвете (нет комплекта)'
            : 'Presente in 1 solo modello (pacchetto top+bottom mancante)'
        : lang === 'en'
          ? `Only in ${[...distinctMacroCats][0]} (no complementary piece)`
          : lang === 'ru'
            ? `Только в категории ${[...distinctMacroCats][0]} (нет пары)`
            : `Presente solo in ${[...distinctMacroCats][0]} (manca capo abbinato)`;

      for (const it of apparelItems) {
        orphansList.push({
          family: fam,
          deliveryScope,
          styleNumber: it.styleNumber,
          styleName: it.styleName,
          category: it.category,
          units: it.units,
          costEur: it.costEur,
          retailEur: it.retailEur,
          reason,
          hasNeutralMitigant,
        });
      }
    }
  }

  // Core continuativi coverage check across core categories (TOPS, BOTTOMS, CAPISPALLA/GIACCHE)
  const coreContinuativiGaps: string[] = [];
  for (const coreCat of ['TOPS', 'BOTTOMS', 'CAPISPALLA/GIACCHE'] as const) {
    const catItems = enrichedOrders.filter((i) => i.category === coreCat);
    if (catItems.length === 0) continue;
    const catCost = catItems.reduce((s, i) => s + i.costEur, 0);
    const contCost = catItems
      .filter((i) => i.colorKind === 'continuativo')
      .reduce((s, i) => s + i.costEur, 0);
    const contShare = catCost > 0 ? (contCost / catCost) * 100 : 0;
    if (contShare < 45) {
      coreContinuativiGaps.push(
        lang === 'en'
          ? `${coreCat}: continuativi coverage is low (${fmtPctIt(contShare)} < 45%)`
          : lang === 'ru'
            ? `${coreCat}: низкая доля базовых цветов (${fmtPctIt(contShare)} < 45%)`
            : `${coreCat}: copertura colori continuativi bassa (${fmtPctIt(contShare)} < 45%)`,
      );
    }
  }

  // ==================== PILLAR 5: PRICE ARCHITECTURE (PER-CATEGORY WEIGHTED TERTILES ON RETAIL) ====================
  const priceArchCalculable = orderHasRetail && hasSellOut && soRetailPresent;
  const priceArchMissingReason = !orderHasRetail
    ? lang === 'en'
      ? 'NON-COMPUTABLE: missing Retail Price column in Draft Order.'
      : lang === 'ru'
        ? 'НЕ РАССЧИТЫВАЕТСЯ: отсутствует розничная цена (Retail) в заказе.'
        : 'NON CALCOLABILE: manca colonna Prezzo Retail nella bozza ordine.'
    : !hasSellOut || !soRetailPresent
      ? lang === 'en'
        ? 'NON-COMPUTABLE: missing Retail Price column in Historical Sell-Out.'
        : lang === 'ru'
          ? 'НЕ РАССЧИТЫВАЕТСЯ: отсутствует розничная цена (Retail) в Sell-Out.'
          : 'NON CALCOLABILE: manca colonna Prezzo Retail nel file Sell-Out.'
      : null;

  const macroThresholds: BlueprintPriceTierThreshold[] = [];
  const tierBuckets: Record<
    'Entry' | 'Core' | 'Top',
    {
      histPurchased: number;
      histSold: number;
      orderUnits: number;
      orderCost: number;
      orderRetail: number;
    }
  > = {
    Entry: {histPurchased: 0, histSold: 0, orderUnits: 0, orderCost: 0, orderRetail: 0},
    Core: {histPurchased: 0, histSold: 0, orderUnits: 0, orderCost: 0, orderRetail: 0},
    Top: {histPurchased: 0, histSold: 0, orderUnits: 0, orderCost: 0, orderRetail: 0},
  };

  let histAvgRetail: number | null = null;
  let orderAvgRetail: number | null = null;
  let inflationPct: number | null = null;

  if (orderHasRetail && orderUnitsTotal > 0) {
    orderAvgRetail = orderRetailTotal / orderUnitsTotal;
  }

  if (priceArchCalculable) {
    const histWithRetail = validSellOutItems.filter(
      (s) => s.retailPrice !== null && s.retailPrice > 0 && s.soldFullPrice > 0,
    );
    const totalHistSoldWithRetail = histWithRetail.reduce((s, r) => s + r.soldFullPrice, 0);
    const totalHistRevWithRetail = histWithRetail.reduce(
      (s, r) => s + (r.retailPrice ?? 0) * r.soldFullPrice,
      0,
    );
    histAvgRetail =
      totalHistSoldWithRetail > 0 ? totalHistRevWithRetail / totalHistSoldWithRetail : null;
    if (histAvgRetail && histAvgRetail > 0 && orderAvgRetail) {
      inflationPct = ((orderAvgRetail - histAvgRetail) / histAvgRetail) * 100;
    }

    const weightedPercentile = (
      sortedPairs: Array<{price: number; weight: number}>,
      pct: number,
    ): number => {
      const totW = sortedPairs.reduce((s, p) => s + p.weight, 0);
      if (totW <= 0) return 0;
      const target = totW * pct;
      let acc = 0;
      for (const p of sortedPairs) {
        acc += p.weight;
        if (acc >= target) return p.price;
      }
      return sortedPairs[sortedPairs.length - 1]?.price ?? 0;
    };

    const thresholdByCat = new Map<BlueprintCategory, {entryMax: number; coreMax: number}>();
    for (const cat of CATEGORY_ORDER) {
      const pairs = histWithRetail
        .filter((r) => r.category === cat)
        .map((r) => ({price: r.retailPrice!, weight: r.soldFullPrice}))
        .sort((a, b) => a.price - b.price);
      if (pairs.length === 0) continue;
      const eMax = weightedPercentile(pairs, 1 / 3);
      const cMax = weightedPercentile(pairs, 2 / 3);
      thresholdByCat.set(cat, {entryMax: eMax, coreMax: cMax});
      macroThresholds.push({
        category: cat,
        entryMax: eMax,
        coreMax: cMax,
        histSoldUnits: pairs.reduce((s, p) => s + p.weight, 0),
      });
    }

    const assignTier = (cat: BlueprintCategory, price: number): 'Entry' | 'Core' | 'Top' => {
      const th = thresholdByCat.get(cat);
      if (!th) return 'Core';
      if (price <= th.entryMax) return 'Entry';
      if (price <= th.coreMax) return 'Core';
      return 'Top';
    };

    const histAllWithRetail = validSellOutItems.filter(
      (s) => s.retailPrice !== null && s.retailPrice > 0,
    );
    for (const r of histAllWithRetail) {
      const tName = assignTier(r.category, r.retailPrice!);
      tierBuckets[tName].histPurchased += r.purchased;
      tierBuckets[tName].histSold += r.soldFullPrice;
    }
    for (const o of enrichedOrders) {
      if (o.unitRetail !== null && o.unitRetail > 0) {
        const tName = assignTier(o.category, o.unitRetail);
        o.priceTier = tName;
        tierBuckets[tName].orderUnits += o.units;
        tierBuckets[tName].orderCost += o.costEur;
        tierBuckets[tName].orderRetail += o.retailEur ?? 0;
      }
    }
  }

  const totalTierHistPurchased =
    tierBuckets.Entry.histPurchased +
    tierBuckets.Core.histPurchased +
    tierBuckets.Top.histPurchased;
  const totalTierHistSold =
    tierBuckets.Entry.histSold + tierBuckets.Core.histSold + tierBuckets.Top.histSold;
  const totalTierHistStPct =
    totalTierHistPurchased > 0 ? (totalTierHistSold / totalTierHistPurchased) * 100 : null;
  const totalTierOrdRetail =
    tierBuckets.Entry.orderRetail +
    tierBuckets.Core.orderRetail +
    tierBuckets.Top.orderRetail;

  const priceTierRows: BlueprintPriceTierRow[] = (['Entry', 'Core', 'Top'] as const).map(
    (tier) => {
      const b = tierBuckets[tier];
      const histShare =
        priceArchCalculable && totalTierHistSold > 0
          ? (b.histSold / totalTierHistSold) * 100
          : null;
      const histSt = b.histPurchased > 0 ? (b.histSold / b.histPurchased) * 100 : null;
      const orderShare =
        priceArchCalculable && totalTierOrdRetail > 0
          ? (b.orderRetail / totalTierOrdRetail) * 100
          : null;
      const deltaPp =
        histShare !== null && orderShare !== null ? orderShare - histShare : null;
      const status: BlueprintStatus =
        deltaPp === null
          ? 'na'
          : Math.abs(deltaPp) <= 3
            ? 'ok'
            : deltaPp > 3
              ? 'over'
              : 'under';
      return {
        tier,
        histSharePct: histShare,
        histStPct: histSt,
        orderUnits: b.orderUnits,
        orderSharePct: orderShare,
        orderCost: b.orderCost,
        orderRetail: priceArchCalculable ? b.orderRetail : null,
        deltaPp,
        status,
        confidence: getBlueprintConfidence(b.histPurchased),
      };
    },
  );

  const entryRow = priceTierRows.find((r) => r.tier === 'Entry');
  const entryLookNote = !priceArchCalculable
    ? priceArchMissingReason ?? ''
    : (entryRow?.orderSharePct ?? 0) < 20
      ? lang === 'en'
        ? `Entry share (${fmtPctIt(entryRow?.orderSharePct ?? 0)}) may be thin for under-jacket tops / wardrobe entry.`
        : lang === 'ru'
          ? `Доля Entry (${fmtPctIt(entryRow?.orderSharePct ?? 0)}) снижена — проверьте наличие базовых топов.`
          : `Fascia Entry al ${fmtPctIt(entryRow?.orderSharePct ?? 0)}: verificare disponibilità sottogiacca/top base per completare il look.`
      : lang === 'en'
        ? `Entry share (${fmtPctIt(entryRow?.orderSharePct ?? 0)}) adequately supports outfit layering.`
        : lang === 'ru'
          ? `Доля Entry (${fmtPctIt(entryRow?.orderSharePct ?? 0)}) достаточна для комплектации образа.`
          : `Fascia Entry al ${fmtPctIt(entryRow?.orderSharePct ?? 0)}: adeguata per completare il look (sottogiacca/top base).`;

  // ==================== OVERALL RISK & VERDICT ====================
  // Risk Rule:
  // High if >15% of cost budget is in over-bought cells (relative index < 0.80 with confidence >= Medium)
  // OR Tops:Bottoms in units is out of range.
  // Medium if 5%–15%; Low if <5%.
  let overBuyHighMedCost = 0;
  for (const catRow of categoryRows) {
    if (
      catRow.relativeIndex !== null &&
      catRow.relativeIndex < 0.8 &&
      (catRow.confidence === 'high' || catRow.confidence === 'medium')
    ) {
      overBuyHighMedCost += catRow.orderCost;
    }
  }
  const overBuyHighMedCostPct =
    orderCostTotal > 0 ? (overBuyHighMedCost / orderCostTotal) * 100 : 0;

  const tbOutOfRange = statusVsTarget === 'over_bottoms' || statusVsTarget === 'under_bottoms';
  const overallRisk: BlueprintRiskLevel =
    overBuyHighMedCostPct > 15 || tbOutOfRange
      ? 'high'
      : overBuyHighMedCostPct >= 5
        ? 'medium'
        : 'low';

  const isVolumeIssue =
    hasSellOut && validPurchasedTotal > 0 && orderUnitsTotal > validPurchasedTotal * 1.1;
  const hasMixIssue =
    tbOutOfRange ||
    categoryRows.some((c) => c.status === 'over' || c.status === 'under') ||
    orphansList.length > 0 ||
    stockoutsList.length > 0;
  const issueType: 'level' | 'mix' | 'solid' = isVolumeIssue
    ? 'level'
    : hasMixIssue
      ? 'mix'
      : 'solid';

  // ==================== BUDGET-NEUTRAL ACTION PLAN (UP TO 5) & SIMULATION ====================
  const actions: BlueprintAction[] = [];
  const lineAdjustments = new Map<number, {deltaQty: number; reason: string}>();

  // Helper to apply balanced pair or direct structural adjustment cleanly on real lines
  const avgOrderUnitCost = orderUnitsTotal > 0 ? orderCostTotal / orderUnitsTotal : 0;
  const avgOrderUnitRetail = orderHasRetail && orderUnitsTotal > 0 ? orderRetailTotal / orderUnitsTotal : null;

  // Candidate Cuts (items in over-exposed / over-bought categories or BOTTOMS if over_bottoms or orphans)
  const sortedCutCandidates = [...enrichedOrders]
    .filter((i) => i.units >= 2 && i.unitCost > 0)
    .sort((a, b) => {
      const catA = categoryRows.find((c) => c.category === a.category);
      const catB = categoryRows.find((c) => c.category === b.category);
      const idxA = catA?.relativeIndex ?? 1.0;
      const idxB = catB?.relativeIndex ?? 1.0;
      return idxA - idxB || b.costEur - a.costEur;
    });

  const sortedBoostCandidates = [...enrichedOrders]
    .filter((i) => i.units >= 1 && i.unitCost > 0)
    .sort((a, b) => {
      const catA = categoryRows.find((c) => c.category === a.category);
      const catB = categoryRows.find((c) => c.category === b.category);
      const idxA = catA?.relativeIndex ?? 1.0;
      const idxB = catB?.relativeIndex ?? 1.0;
      return idxB - idxA || b.costEur - a.costEur;
    });

  // Action 1: If LIVELLO volume > +10% above historical capacity
  if (isVolumeIssue && validPurchasedTotal > 0) {
    const excessUnits = Math.max(1, Math.round(orderUnitsTotal - validPurchasedTotal * 1.1));
    const estCost = excessUnits * avgOrderUnitCost;
    const estRetail = avgOrderUnitRetail ? excessUnits * avgOrderUnitRetail : null;
    actions.push({
      priority: 1,
      verbKey: 'cut',
      verbLabel: tr.verbs.cut,
      actionText:
        lang === 'en'
          ? `Cut total order volume by -${excessUnits} pcs across lowest-index SKUs to align total depth with historical capacity (+10% max tolerance).`
          : lang === 'ru'
            ? `Сократите общий объём заказа на -${excessUnits} шт. по моделям с минимальным индексом для соответствия исторической ёмкости (+10%).`
            : `Taglia il volume complessivo di -${excessUnits} pz sulle celle con indice relativo <0,80 per rientrare nella capacità storica (+10% max).`,
      supportingData:
        lang === 'en'
          ? `Order ${orderUnitsTotal} pcs vs hist. purchased ${validPurchasedTotal} pcs`
          : lang === 'ru'
            ? `Заказ ${orderUnitsTotal} шт. vs ист. закупка ${validPurchasedTotal} шт.`
            : `Bozza ${orderUnitsTotal} pz vs acquistato storico ${validPurchasedTotal} pz`,
      deltaUnits: -excessUnits,
      deltaCostEur: -estCost,
      deltaRetailEur: estRetail !== null ? -estRetail : null,
      riskIfSkipped:
        lang === 'en'
          ? 'Structural over-stock and high markdown exposure across all categories.'
          : lang === 'ru'
            ? 'Структурное затоваривание и уценка по всей коллекции.'
            : 'Sovra-stock strutturale e pressione su saldi di fine stagione.',
      confidence: getBlueprintConfidence(validPurchasedTotal),
    });
  }

  // Action 2: Tops:Bottoms Rebalance (Budget-Neutral!)
  if (tbOutOfRange && topsUnits > 0 && bottomsUnits > 0) {
    const isOverBottoms = statusVsTarget === 'over_bottoms';
    const cutCat: BlueprintCategory = isOverBottoms ? 'BOTTOMS' : 'TOPS';
    const boostCat: BlueprintCategory = isOverBottoms ? 'TOPS' : 'BOTTOMS';
    const cutCandidates = sortedCutCandidates.filter((i) => i.category === cutCat);
    const boostCandidates = sortedBoostCandidates.filter((i) => i.category === boostCat);

    if (cutCandidates.length > 0 && boostCandidates.length > 0) {
      const donor = cutCandidates[0];
      const receiver = boostCandidates[0];
      const maxCut = Math.max(1, Math.min(Math.floor(donor.units / 2), 4));
      const cutCost = maxCut * donor.unitCost;
      const boostQty = Math.max(1, Math.round(cutCost / Math.max(1, receiver.unitCost)));
      const netCost = boostQty * receiver.unitCost - cutCost;
      const netRetail =
        donor.unitRetail && receiver.unitRetail
          ? boostQty * receiver.unitRetail - maxCut * donor.unitRetail
          : null;

      lineAdjustments.set(donor.idx, {
        deltaQty: -maxCut,
        reason: `${tr.verbs.cut} (-${maxCut} pz) per ribilanciamento Tops:Bottoms`,
      });
      lineAdjustments.set(receiver.idx, {
        deltaQty: boostQty,
        reason: `${tr.verbs.increase} (+${boostQty} pz) per ribilanciamento Tops:Bottoms`,
      });

      actions.push({
        priority: actions.length + 1,
        verbKey: 'shift',
        verbLabel: tr.verbs.shift,
        actionText:
          lang === 'en'
            ? `Cut ${maxCut} pcs from ${donor.styleName} (#${donor.styleNumber}, ${cutCat}) and increase ${receiver.styleName} (#${receiver.styleNumber}, ${boostCat}) by +${boostQty} pcs.`
            : lang === 'ru'
              ? `Сократите ${maxCut} шт. у ${donor.styleName} (#${donor.styleNumber}, ${cutCat}) и увеличьте ${receiver.styleName} (#${receiver.styleNumber}, ${boostCat}) на +${boostQty} шт.`
              : `Taglia -${maxCut} pz su ${donor.styleName} (#${donor.styleNumber}, ${cutCat}) e aumenta +${boostQty} pz su ${receiver.styleName} (#${receiver.styleNumber}, ${boostCat}).`,
        supportingData:
          lang === 'en'
            ? `Current Tops:Bottoms ${fmtRatioIt(orderUnitsRatioVarA)} vs target ${fmtRatioIt(targetRatio)}`
            : lang === 'ru'
              ? `Текущий Tops:Bottoms ${fmtRatioIt(orderUnitsRatioVarA)} vs цель ${fmtRatioIt(targetRatio)}`
              : `Tops:Bottoms attuale ${fmtRatioIt(orderUnitsRatioVarA)} vs obiettivo ${fmtRatioIt(targetRatio)}`,
        deltaUnits: boostQty - maxCut,
        deltaCostEur: netCost,
        deltaRetailEur: netRetail,
        riskIfSkipped:
          lang === 'en'
            ? 'Missing top/bottom outfit pairings and lost multiple-item sales.'
            : lang === 'ru'
              ? 'Недостаток сочетаемых пар и потеря комплексных продаж.'
              : 'Mancanza di abbinamenti look Top+Bottom e perdita di vendite multiple.',
        confidence: histConfidence === 'na' ? 'medium' : histConfidence,
      });
    }
  }

  // Action 3: Ceremony / Over-bought Category Reallocation -> High-rotation Core (Knitwear/Blouses) or Stockout
  const highRotationTopCandidate = sortedBoostCandidates.find(
    (i) => i.category === 'TOPS' && !lineAdjustments.has(i.idx),
  );
  const ceremonyOrInteriCut = sortedCutCandidates.find(
    (i) =>
      (i.isCeremony || i.category === 'INTERI') &&
      !lineAdjustments.has(i.idx) &&
      i.units >= 2,
  );
  if (
    ceremonyOrInteriCut &&
    highRotationTopCandidate &&
    actions.length < 5 &&
    (ceremonyPct > 10 ||
      (categoryRows.find((c) => c.category === 'INTERI')?.relativeIndex ?? 1) < 0.8)
  ) {
    const cutQ = Math.max(1, Math.min(Math.floor(ceremonyOrInteriCut.units / 2), 3));
    const cutCost = cutQ * ceremonyOrInteriCut.unitCost;
    const boostQ = Math.max(1, Math.round(cutCost / Math.max(1, highRotationTopCandidate.unitCost)));
    const netCost = boostQ * highRotationTopCandidate.unitCost - cutCost;
    const netRetail =
      ceremonyOrInteriCut.unitRetail && highRotationTopCandidate.unitRetail
        ? boostQ * highRotationTopCandidate.unitRetail - cutQ * ceremonyOrInteriCut.unitRetail
        : null;

    lineAdjustments.set(ceremonyOrInteriCut.idx, {
      deltaQty: -cutQ,
      reason: `${tr.verbs.cut} (-${cutQ} pz) rischio invenduto Interi/Cerimonia`,
    });
    lineAdjustments.set(highRotationTopCandidate.idx, {
      deltaQty: boostQ,
      reason: `${tr.verbs.increase} (+${boostQ} pz) core alta rotazione`,
    });

    actions.push({
      priority: actions.length + 1,
      verbKey: 'shift',
      verbLabel: tr.verbs.shift,
      actionText:
        lang === 'en'
          ? `Shift budget from ${ceremonyOrInteriCut.styleName} (-${cutQ} pcs) into core TOPS ${highRotationTopCandidate.styleName} (+${boostQ} pcs).`
          : lang === 'ru'
            ? `Перенесите бюджет с ${ceremonyOrInteriCut.styleName} (-${cutQ} шт.) на базовый TOPS ${highRotationTopCandidate.styleName} (+${boostQ} шт.).`
            : `Sposta budget tagliando -${cutQ} pz su ${ceremonyOrInteriCut.styleName} (${ceremonyOrInteriCut.category}) verso +${boostQ} pz sul core ${highRotationTopCandidate.styleName}.`,
      supportingData:
        lang === 'en'
          ? `INTERI/Ceremony high markdown risk; core TOPS drives look completion`
          : lang === 'ru'
            ? `Риск остатков в группе платьев/церемонии; TOPS формирует основу образа`
            : `Cerimonia/Interi ad alto rischio saldo; core maglieria/bluse ad alta rotazione`,
      deltaUnits: boostQ - cutQ,
      deltaCostEur: netCost,
      deltaRetailEur: netRetail,
      riskIfSkipped:
        lang === 'en'
          ? 'End-of-season markdown concentration on occasion dresses.'
          : lang === 'ru'
            ? 'Затоваривание в категории нарядных платьев.'
            : 'Rischio invenduto concentrato su capi occasione/cerimonia.',
      confidence: hasSellOut ? 'medium' : 'low',
    });
  }

  // Action 4: Orphan Accent Color Pairing or Trim (Budget-Neutral!)
  if (orphansList.length > 0 && actions.length < 5) {
    const biggestOrphan = [...orphansList].sort((a, b) => b.costEur - a.costEur)[0];
    const orphanOrderItem = enrichedOrders.find(
      (i) =>
        i.styleNumber === biggestOrphan.styleNumber &&
        i.colorFamily === biggestOrphan.family &&
        !lineAdjustments.has(i.idx),
    );
    const companionCont = enrichedOrders.find(
      (i) =>
        i.colorKind === 'continuativo' &&
        i.category !== biggestOrphan.category &&
        (i.category === 'TOPS' || i.category === 'BOTTOMS') &&
        !lineAdjustments.has(i.idx),
    );
    if (orphanOrderItem && companionCont && orphanOrderItem.units >= 2) {
      const cutQ = 1;
      const cutCost = cutQ * orphanOrderItem.unitCost;
      const addQ = Math.max(1, Math.round(cutCost / Math.max(1, companionCont.unitCost)));
      lineAdjustments.set(orphanOrderItem.idx, {
        deltaQty: -cutQ,
        reason: `${tr.verbs.cut} (-${cutQ} pz) colore moda orfano ${biggestOrphan.family}`,
      });
      lineAdjustments.set(companionCont.idx, {
        deltaQty: addQ,
        reason: `${tr.verbs.increase} (+${addQ} pz) supporto continuativo`,
      });
      actions.push({
        priority: actions.length + 1,
        verbKey: 'shift',
        verbLabel: tr.verbs.shift,
        actionText:
          lang === 'en'
            ? `Trim orphan accent "${biggestOrphan.family}" on ${orphanOrderItem.styleName} (-${cutQ} pc) and reinforce neutral core ${companionCont.styleName} (+${addQ} pcs).`
            : lang === 'ru'
              ? `Сократите одиночный акцент «${biggestOrphan.family}» у ${orphanOrderItem.styleName} (-${cutQ} шт.) в пользу базового ${companionCont.styleName} (+${addQ} шт.).`
              : `Taglia -${cutQ} pz sull’accento orfano ${biggestOrphan.family} (${orphanOrderItem.styleName}) e sposta +${addQ} pz sul continuativo ${companionCont.styleName}.`,
        supportingData:
          lang === 'en'
            ? `${orphansList.length} orphan fashion color items lack top+bottom outfit pairing`
            : lang === 'ru'
              ? `${orphansList.length} позиций в одиночных акцентных цветах без комплекта`
              : `${orphansList.length} SKU colore moda orfani senza pacchetto top+bottom coordinato`,
        deltaUnits: addQ - cutQ,
        deltaCostEur: addQ * companionCont.unitCost - cutCost,
        deltaRetailEur:
          orphanOrderItem.unitRetail && companionCont.unitRetail
            ? addQ * companionCont.unitRetail - cutQ * orphanOrderItem.unitRetail
            : null,
        riskIfSkipped:
          lang === 'en'
            ? 'Isolated accent pieces harder to merchandise into total looks.'
            : lang === 'ru'
              ? 'Одиночные акцентные позиции сложнее продать в образе.'
              : 'Capi moda isolati senza pacchetto colore completo riducono la vendibilità del look.',
        confidence: hasSellOut ? 'medium' : 'low',
      });
    }
  }

  // Action 5: Stockout / Size Curve Central Core (IT 44-48 vs Wings 38/40/50)
  if (stockoutsList.length > 0 && actions.length < 5) {
    const topSo = stockoutsList[0];
    actions.push({
      priority: actions.length + 1,
      verbKey: 'increase',
      verbLabel: tr.verbs.increase,
      actionText:
        lang === 'en'
          ? `Shift size depth from low-turn extreme sizes (IT 38/50) to ${topSo.category} size ${topSo.size} (budget-neutral across existing SKUs).`
          : lang === 'ru'
            ? `Перенесите глубину с крайних размеров (38/50) на размер ${topSo.size} в ${topSo.category} в рамках текущего бюджета.`
            : `Sposta profondità dalle taglie estreme (IT 38/50) verso ${topSo.category} taglia ${topSo.size} mantenendo neutro il budget a costo.`,
      supportingData:
        lang === 'en'
          ? `Hist. stockout on ${topSo.category} ${topSo.size}: ST% ${fmtPctIt(topSo.stPct)} (${topSo.sold}/${topSo.purchased} pcs)${topSo.priorityHigh8w ? ' <=8w priority' : ''}`
          : lang === 'ru'
            ? `Исторический дефицит ${topSo.category} р.${topSo.size}: ST% ${fmtPctIt(topSo.stPct)} (${topSo.sold}/${topSo.purchased} шт.)`
            : `Rottura storica ${topSo.category} tg. ${topSo.size}: ST% ${fmtPctIt(topSo.stPct)} (${topSo.sold}/${topSo.purchased} pz)${topSo.priorityHigh8w ? ' — priorità alta ≤8 sett.' : ''}`,
      deltaUnits: 0,
      deltaCostEur: 0,
      deltaRetailEur: 0,
      riskIfSkipped:
        lang === 'en'
          ? 'Early stockout on core sizes forcing lost full-price sales.'
          : lang === 'ru'
            ? 'Раннее вымывание базовых размеров и потеря продаж по полной цене.'
            : 'Esaurimento precoce della taglia in rottura con perdita di venduto a prezzo pieno.',
      confidence: getBlueprintConfidence(topSo.purchased),
    });
  }

  // ==================== BUILD BEFORE / AFTER SIMULATION ====================
  const computeSnapshot = (useAdjusted: boolean): BlueprintSimulationSnapshot => {
    let units = 0;
    let costEur = 0;
    let retailEur = 0;
    let topsU = 0;
    let botsU = 0;
    let topsV = 0;
    let botsV = 0;
    let topTierRetail = 0;
    let totalTierRetail = 0;
    const catCosts: Record<BlueprintCategory, number> = {
      TOPS: 0,
      BOTTOMS: 0,
      'CAPISPALLA/GIACCHE': 0,
      INTERI: 0,
      ACCESSORI: 0,
      'DA VERIFICARE': 0,
    };

    for (const item of enrichedOrders) {
      const adj = useAdjusted ? lineAdjustments.get(item.idx)?.deltaQty ?? 0 : 0;
      const q = Math.max(0, item.units + adj);
      const c = q * item.unitCost;
      const r = item.unitRetail !== null ? q * item.unitRetail : 0;
      units += q;
      costEur += c;
      if (orderHasRetail) retailEur += r;
      if (priceArchCalculable && item.priceTier && r > 0) {
        totalTierRetail += r;
        if (item.priceTier === 'Top') topTierRetail += r;
      }
      catCosts[item.category] += orderHasRetail && item.unitRetail ? r : c;
      const valForRatio = orderHasRetail && item.unitRetail ? r : c;
      if (item.category === 'TOPS') {
        topsU += q;
        topsV += valForRatio;
      } else if (item.category === 'BOTTOMS') {
        botsU += q;
        botsV += valForRatio;
      }
    }

    const denom = Object.values(catCosts).reduce((a, b) => a + b, 0) || 1;
    const categoryShares: Record<BlueprintCategory, number> = {
      TOPS: (catCosts.TOPS / denom) * 100,
      BOTTOMS: (catCosts.BOTTOMS / denom) * 100,
      'CAPISPALLA/GIACCHE': (catCosts['CAPISPALLA/GIACCHE'] / denom) * 100,
      INTERI: (catCosts.INTERI / denom) * 100,
      ACCESSORI: (catCosts.ACCESSORI / denom) * 100,
      'DA VERIFICARE': (catCosts['DA VERIFICARE'] / denom) * 100,
    };

    return {
      units,
      costEur,
      retailEur: orderHasRetail ? retailEur : null,
      topsBottomsUnitsRatio: botsU > 0 ? topsU / botsU : null,
      topsBottomsValueRatio: botsV > 0 ? topsV / botsV : null,
      topTierSharePct:
        priceArchCalculable && totalTierRetail > 0
          ? (topTierRetail / totalTierRetail) * 100
          : priceTierRows.find((t) => t.tier === 'Top')?.orderSharePct ?? null,
      categoryShares,
    };
  };

  let beforeSnap = computeSnapshot(false);
  let afterSnap = computeSnapshot(true);
  let budgetDeltaEur = afterSnap.costEur - beforeSnap.costEur;
  let budgetDeltaPct =
    beforeSnap.costEur > 0 ? (budgetDeltaEur / beforeSnap.costEur) * 100 : 0;

  // Enforce strict ±2% budget neutrality loop if simulation drifted > 2% (both positive and negative)
  if (Math.abs(budgetDeltaPct) > 2.0 && lineAdjustments.size > 0) {
    const excessCost = budgetDeltaEur;
    const balanceTag =
      lang === 'en'
        ? 'budget neutrality ±2%'
        : lang === 'ru'
          ? 'нейтральность бюджета ±2%'
          : 'vincolo budget ±2%';
    const pzLabel = lang === 'en' ? 'pcs' : lang === 'ru' ? 'шт.' : 'pz';
    if (excessCost > 0) {
      const trimmer = sortedCutCandidates.find(
        (i) => i.units >= 2 && !lineAdjustments.has(i.idx),
      );
      if (trimmer && trimmer.unitCost > 0) {
        const trimQ = Math.min(
          trimmer.units - 1,
          Math.max(1, Math.round(excessCost / trimmer.unitCost)),
        );
        lineAdjustments.set(trimmer.idx, {
          deltaQty: -trimQ,
          reason: `${tr.verbs.cut} (-${trimQ} ${pzLabel}) ${balanceTag}`,
        });
      }
    } else if (excessCost < 0) {
      const neededCost = -excessCost;
      const booster = enrichedOrders
        .filter((i) => !i.isCeremony && i.unitCost > 0 && !lineAdjustments.has(i.idx))
        .sort((a, b) => b.units - a.units)[0];
      if (booster) {
        const addQ = Math.max(1, Math.round(neededCost / booster.unitCost));
        lineAdjustments.set(booster.idx, {
          deltaQty: addQ,
          reason: `${tr.verbs.increase} (+${addQ} ${pzLabel}) ${balanceTag}`,
        });
      }
    }
    afterSnap = computeSnapshot(true);
    budgetDeltaEur = afterSnap.costEur - beforeSnap.costEur;
    budgetDeltaPct =
      beforeSnap.costEur > 0 ? (budgetDeltaEur / beforeSnap.costEur) * 100 : 0;
  }

  const withinBudgetConstraint = Math.abs(budgetDeltaPct) <= 2.0;

  // ==================== BUILD CRUSCOTTO COMPARATIVO ====================
  const cruscotto: BlueprintCruscottoRow[] = [
    ...categoryRows.map((c) => ({
      section: 'category' as const,
      label: c.category,
      histPct: fmtPctIt(c.histSharePct),
      orderPct: fmtPctIt(c.orderSharePct),
      deltaStr:
        c.histSharePct !== null
          ? `${c.orderSharePct - c.histSharePct >= 0 ? '+' : ''}${fmtNumIt(c.orderSharePct - c.histSharePct)} pp`
          : 'N/D',
      implicitStStr: fmtPctIt(c.implicitStPct),
      status: c.status,
      confidence: c.confidence,
    })),
    {
      section: 'ratio',
      label:
        lang === 'en'
          ? 'Tops : Bottoms (Units, vs 1.67 / target)'
          : lang === 'ru'
            ? 'Tops : Bottoms (шт., vs 1,67 / цель)'
            : 'Tops : Bottoms (Unità vs 1,67 / obiettivo)',
      histPct: fmtRatioIt(histUnitsRatio),
      orderPct: `${fmtRatioIt(orderUnitsRatioVarA)} (obs. ${fmtRatioIt(targetRatio)})`,
      deltaStr:
        orderUnitsRatioVarA !== null
          ? `${orderUnitsRatioVarA - targetRatio >= 0 ? '+' : ''}${fmtNumIt(orderUnitsRatioVarA - targetRatio, 2)}`
          : 'N/D',
      implicitStStr: '-',
      status:
        statusVsTarget === 'ok'
          ? 'ok'
          : statusVsTarget === 'over_bottoms'
            ? 'over'
            : statusVsTarget === 'under_bottoms'
              ? 'under'
              : 'na',
      confidence: histConfidence,
    },
    {
      section: 'ratio',
      label:
        lang === 'en'
          ? 'Tops : Bottoms (Value)'
          : lang === 'ru'
            ? 'Tops : Bottoms (стоимость)'
            : 'Tops : Bottoms (Valore)',
      histPct: fmtRatioIt(histValueRatio),
      orderPct: fmtRatioIt(orderValueRatio),
      deltaStr:
        orderValueRatio !== null
          ? `${orderValueRatio - targetRatio >= 0 ? '+' : ''}${fmtNumIt(orderValueRatio - targetRatio, 2)}`
          : 'N/D',
      implicitStStr: '-',
      status:
        valStatus === 'ok'
          ? 'ok'
          : valStatus === 'over_bottoms'
            ? 'over'
            : valStatus === 'under_bottoms'
              ? 'under'
              : 'na',
      confidence: histConfidence,
    },
    ...priceTierRows.map((p) => ({
      section: 'priceTier' as const,
      label: `${lang === 'en' ? 'Price Tier' : lang === 'ru' ? 'Ценовой сегмент' : 'Fascia Prezzo'}: ${p.tier}`,
      histPct: fmtPctIt(p.histSharePct),
      orderPct: fmtPctIt(p.orderSharePct),
      deltaStr:
        p.deltaPp !== null
          ? `${p.deltaPp >= 0 ? '+' : ''}${fmtNumIt(p.deltaPp)} pp`
          : 'N/D',
      implicitStStr: fmtPctIt(p.histStPct),
      status: p.status,
      confidence: p.confidence,
    })),
  ];

  // ==================== VERDICT LINES (MAX 5 LINES) ====================
  const verdictLines: string[] = [];
  if (lang === 'en') {
    verdictLines.push(
      `Overall Risk: ${tr.risk[overallRisk].toUpperCase()} | Primary Diagnosis: ${tr.issueLabels[issueType]} (Over-buy High/Med cost: ${fmtPctIt(overBuyHighMedCostPct)}).`,
    );
    verdictLines.push(
      `Draft Order: ${orderUnitsTotal.toLocaleString('it-IT')} pcs · ${fmtEurIt(orderCostTotal, true)} at cost${orderHasRetail ? ` · ${fmtEurIt(orderRetailTotal, true)} retail` : ''}.`,
    );
    verdictLines.push(
      `Strengths: Continuativi at ${fmtPctIt(continuativiPct)} of textile cost; Tops:Bottoms units = ${fmtRatioIt(orderUnitsRatioVarA)} (benchmark 1,67:1; target ${fmtRatioIt(targetRatio)}).`,
    );
    verdictLines.push(
      `Unsold Risks: ${orphansList.length} fashion color orphan lines; ${stockoutsList.length} historical stockouts; ceremony at ${fmtPctIt(ceremonyPct)} of cost.`,
    );
  } else if (lang === 'ru') {
    verdictLines.push(
      `Общий риск: ${tr.risk[overallRisk].toUpperCase()} | Главный фокус: ${tr.issueLabels[issueType]} (доля перекупленных ячеек: ${fmtPctIt(overBuyHighMedCostPct)}).`,
    );
    verdictLines.push(
      `Проект заказа: ${orderUnitsTotal.toLocaleString('it-IT')} шт. · ${fmtEurIt(orderCostTotal, true)} (себестоимость)${orderHasRetail ? ` · ${fmtEurIt(orderRetailTotal, true)} (Retail)` : ''}.`,
    );
    verdictLines.push(
      `Сильные стороны: базовые цвета ${fmtPctIt(continuativiPct)}; соотношение Tops:Bottoms = ${fmtRatioIt(orderUnitsRatioVarA)} (бенчмарк 1,67:1; цель ${fmtRatioIt(targetRatio)}).`,
    );
    verdictLines.push(
      `Риски остатков: ${orphansList.length} позиций с одиночными цветами-акцентами; ${stockoutsList.length} исторических дефицитов; вечерняя группа ${fmtPctIt(ceremonyPct)}.`,
    );
  } else {
    verdictLines.push(
      `Rischio Complessivo: ${tr.risk[overallRisk].toUpperCase()} | Problema principale: ${tr.issueLabels[issueType]} (budget in sovra-acquisto conf. ≥Media: ${fmtPctIt(overBuyHighMedCostPct)}).`,
    );
    verdictLines.push(
      `Bozza Ordine: ${orderUnitsTotal.toLocaleString('it-IT')} pz · ${fmtEurIt(orderCostTotal, true)} a costo${orderHasRetail ? ` · ${fmtEurIt(orderRetailTotal, true)} a retail` : ''}.`,
    );
    verdictLines.push(
      `Punti di forza: Continuativi al ${fmtPctIt(continuativiPct)} sul tessile; Tops:Bottoms unità = ${fmtRatioIt(orderUnitsRatioVarA)} (benchmark 1,67:1, obiettivo ${fmtRatioIt(targetRatio)}).`,
    );
    verdictLines.push(
      `Rischi invenduto: ${orphansList.length} righe colore moda orfane; ${stockoutsList.length} rotture storiche censurate; cerimonia al ${fmtPctIt(ceremonyPct)} del budget a costo.`,
    );
  }

  // ==================== REVISED ORDER LINES FOR EXCEL ====================
  const cutSizePriority = ['38', '50', '52', '36', '40', '48', '42', '44', '46'];
  const addSizePriority = ['46', '44', '48', '42', 'M', 'S', 'L'];
  const revisedOrderLines: RevisedOrderLine[] = [];
  for (const item of enrichedOrders) {
    const adj = lineAdjustments.get(item.idx);
    const totalDelta = adj?.deltaQty ?? 0;
    const sizeEntries = Object.entries(item.sizeBuckets);
    if (sizeEntries.length > 0) {
      const deltaByIdx = new Array<number>(sizeEntries.length).fill(0);
      if (totalDelta < 0) {
        let remainingCut = -totalDelta;
        const rankedIndices = sizeEntries
          .map(([bKey], i) => {
            const sz = bKey.split('::')[1] ?? 'TU';
            const prio = cutSizePriority.indexOf(sz);
            return {i, prio: prio === -1 ? 999 : prio};
          })
          .sort((a, b) => a.prio - b.prio)
          .map((x) => x.i);
        for (const sIdx of rankedIndices) {
          if (remainingCut <= 0) break;
          const avail = sizeEntries[sIdx][1].units;
          const cutHere = Math.min(avail, remainingCut);
          deltaByIdx[sIdx] = -cutHere;
          remainingCut -= cutHere;
        }
      } else if (totalDelta > 0) {
        let targetIdx = 0;
        let bestRank = 999;
        sizeEntries.forEach(([bKey], i) => {
          const sz = bKey.split('::')[1] ?? 'TU';
          const prio = addSizePriority.indexOf(sz);
          if (prio !== -1 && prio < bestRank) {
            bestRank = prio;
            targetIdx = i;
          }
        });
        deltaByIdx[targetIdx] = totalDelta;
      }

      sizeEntries.forEach(([bKey, sVal], sIdx) => {
        const sizePart = bKey.split('::')[1] ?? 'TU';
        const szDelta = deltaByIdx[sIdx];
        const qtyProp = Math.max(0, sVal.units + szDelta);
        revisedOrderLines.push({
          category: item.category,
          styleNumber: item.styleNumber,
          styleName: item.styleName,
          colorName: item.colorName,
          size: sizePart,
          qtyDraft: sVal.units,
          qtyProposed: qtyProp,
          deltaQty: qtyProp - sVal.units,
          unitCost: item.unitCost,
          deltaCost: (qtyProp - sVal.units) * item.unitCost,
          unitRetail: item.unitRetail,
          deltaRetail: item.unitRetail !== null ? (qtyProp - sVal.units) * item.unitRetail : null,
          reason:
            szDelta !== 0
              ? adj?.reason ?? ''
              : lang === 'en'
                ? 'Confirm draft qty'
                : lang === 'ru'
                  ? 'Подтвердить'
                  : 'Conferma bozza',
        });
      });
    } else {
      const qtyProp = Math.max(0, item.units + totalDelta);
      revisedOrderLines.push({
        category: item.category,
        styleNumber: item.styleNumber,
        styleName: item.styleName,
        colorName: item.colorName,
        size: 'N/D',
        qtyDraft: item.units,
        qtyProposed: qtyProp,
        deltaQty: qtyProp - item.units,
        unitCost: item.unitCost,
        deltaCost: (qtyProp - item.units) * item.unitCost,
        unitRetail: item.unitRetail,
        deltaRetail: item.unitRetail !== null ? (qtyProp - item.units) * item.unitRetail : null,
        reason:
          totalDelta !== 0
            ? adj?.reason ?? ''
            : lang === 'en'
              ? 'Confirm draft qty'
              : lang === 'ru'
                ? 'Подтвердить'
                : 'Conferma bozza',
      });
    }
  }

  // Build Section 5 notes & assumptions
  const nonCalculable: string[] = [];
  if (!hasSellOut) {
    nonCalculable.push(
      lang === 'en'
        ? 'NON-COMPUTABLE: Historical Sell-Out file absent (ST%, stockout censoring, expected demand, and historical ratios unavailable).'
        : lang === 'ru'
          ? 'НЕ РАССЧИТЫВАЕТСЯ: файл исторического Sell-Out отсутствует.'
          : 'NON CALCOLABILE: manca dataset Sell-Out storico (ST%, domanda attesa, indici relativi).',
    );
  }
  if (priceArchMissingReason) nonCalculable.push(priceArchMissingReason);

  const collapsedSections = sizeSections.filter((s) =>
    s.rows.some((r) => r.histPurchasedKnown === false),
  );
  if (collapsedSections.length > 0) {
    const collapsedNames = collapsedSections.map((s) => s.sectionTitle).join(', ');
    nonCalculable.push(
      lang === 'en'
        ? `PER-SIZE ST% PP IN §4.3 (${collapsedNames}): POS Sell-Out file reports 0 stock on sized lines and groups unsold inventory under size U; per-size ST% PP is marked N/A, while category-level ST% PP is complete and reconciled with §4.1.`
        : lang === 'ru'
          ? `ST% PP ПО РАЗМЕРАМ В §4.3 (${collapsedNames}): в файле Sell-Out остаток по отдельным размерам равен 0, а непроданный товар отнесён на код U; ST% PP по размерам = Н/Д, но итоговый ST% PP по категории полностью сверен с §4.1.`
          : `ST% PP PER SINGOLA TAGLIA IN §4.3 (${collapsedNames}): il file Sell-Out riporta giacenza 0 sulle singole taglie esplose e accorpa tutto l'invenduto su codice U; per singola taglia ST% PP è N/D, mentre la ST% PP totale di categoria è completa e riconciliata con §4.1.`,
    );
  }

  if (hasSellOut) {
    const soMissingPriceRows = validSellOutItems.filter(
      (s) => s.retailPrice === null || s.retailPrice <= 0,
    );
    if (soMissingPriceRows.length > 0 && soRetailPresent) {
      const missPcs = soMissingPriceRows.reduce((s, r) => s + r.purchased, 0);
      nonCalculable.push(
        lang === 'en'
          ? `SELL-OUT MISSING RETAIL PRICE: ${soMissingPriceRows.length} row(s) (${missPcs} pcs) lack Retail Price and are excluded from §4.5 price-tier bucketing.`
          : lang === 'ru'
            ? `СТРОКИ SELL-OUT БЕЗ ЦЕНЫ RETAIL: ${soMissingPriceRows.length} строк (${missPcs} шт.) без розничной цены исключены из сегментации §4.5.`
            : `RIGHE SELL-OUT PRIVE DI PREZZO RETAIL: ${soMissingPriceRows.length} riga/righe (${missPcs} pz) senza Prezzo Sell-Out escluse dalle fasce prezzo §4.5.`,
      );
    }

    const unmappedHistCodes = new Set<string>();
    let unmappedHistUnits = 0;
    for (const so of sellOutRows) {
      const rawC = so.color.trim();
      if (!rawC || !/^\d{3,4}$/.test(rawC)) continue;
      const norm = normalizeBlueprintColor(rawC, colorOverrides, colorCodeToLabel);
      if (norm.family === 'Altro / Neutro') {
        unmappedHistCodes.add(rawC);
        unmappedHistUnits += Math.max(0, so.purchased || so.stock || 0);
      }
    }
    if (unmappedHistCodes.size > 0) {
      const previewCodes = [...unmappedHistCodes].sort().slice(0, 8).join(', ');
      nonCalculable.push(
        lang === 'en'
          ? `UNMAPPED HISTORICAL COLOR CODES: ${unmappedHistCodes.size} numeric code(s) (${unmappedHistUnits} pcs, e.g. ${previewCodes}) lack a descriptive color name and are grouped in "Altro / Neutro".`
          : lang === 'ru'
            ? `НЕРАСПОЗНАННЫЕ КОДЫ ЦВЕТА SELL-OUT: ${unmappedHistCodes.size} числовых кодов (${unmappedHistUnits} шт., напр. ${previewCodes}) без описания отнесены в «Altro / Neutro».`
            : `CODICI COLORE STORICI NON MAPPATI: ${unmappedHistCodes.size} codici numerici (${unmappedHistUnits} pz, es. ${previewCodes}) privi di descrizione testuale nel catalogo/CSV, raggruppati in "Altro / Neutro".`,
      );
    }

    const newStylesCount = allModelImpacts.filter((m) => m.histStPct === null).length;
    if (newStylesCount > 0 && allModelImpacts.length > 0) {
      nonCalculable.push(
        lang === 'en'
          ? `STYLE-LEVEL HIST ST% IN TOP 10: ${newStylesCount} of ${allModelImpacts.length} draft order styles have no exact historical match by style number/name (Hist ST% = N/D; Implicit ST% evaluated by category analogy).`
          : lang === 'ru'
            ? `ИСТОРИЧЕСКИЙ ST% МОДЕЛЕЙ В ТОП-10: ${newStylesCount} из ${allModelImpacts.length} моделей нового заказа отсутствуют в истории продаж (Hist ST% = Н/Д; Неявн. ST% рассчитан по аналогии категории).`
            : `ST% STORICO PER SINGOLO MODELLO: ${newStylesCount} su ${allModelImpacts.length} modelli della bozza ordine sono nuovi senza storico diretto nel file Sell-Out (ST% storico = N/D; ST% implicito e Indice calcolati per analogia di categoria).`,
      );
    }
  }

  const assumptions: string[] =
    lang === 'en'
      ? [
          `ASSUMPTION: Expected full-price growth = 0% (default). Stockout multiplier = x1.15 (applied only where ST% >= 80% & purchased >= 10).`,
          `DEFAULTS: Budget OTB = ${fmtEurIt(orderCostTotal, true)} (±2%); Min lot = none known; Replenishment/chase = unavailable; Scope = ${marketLabel}.`,
          `LIMITATIONS: Full-price ST% is a desirability floor (demand may shift to markdowns); sold units are censored by stock availability (stockouts underestimate demand).`,
          `TWIN-SET: Counted as 1 unit of sale; Variant (a) 1 top = ${fmtRatioIt(orderUnitsRatioVarA)}, Variant (b) 2 pairing options = ${fmtRatioIt(orderUnitsRatioVarB)}. Outerwear ALWAYS excluded.`,
        ]
      : lang === 'ru'
        ? [
            `ДОПУЩЕНИЕ: ожидаемый рост продаж по полной цене = 0%. Коэффициент дефицита = x1,15 (применяется при ST% >= 80% и закупке >= 10 шт.).`,
            `УМОЛЧАНИЯ: бюджет OTB = ${fmtEurIt(orderCostTotal, true)} (±2%); минимальный лот/доподсортировка = не заданы; периметр = ${marketLabel}.`,
            `ОГРАНИЧЕНИЯ: ST% по полной цене — минимальный уровень спроса (часть спроса уходит в распродажу); дефициты занижают фактический спрос.`,
            `TWIN-SET: учитывается как 1 ед. продажи; вариант (а) = 1 верх (${fmtRatioIt(orderUnitsRatioVarA)}), вариант (б) = 2 опции сочетания (${fmtRatioIt(orderUnitsRatioVarB)}). Верхняя одежда всегда отдельно.`,
          ]
        : [
            `ASSUNZIONE: crescita attesa PP = 0% (default). Moltiplicatore rotture di stock = ×1,15 (solo celle ST% >= 80% con acquistato >= 10).`,
            `DEFAULT CONTESTO: Budget OTB = ${fmtEurIt(orderCostTotal, true)} (vincolo ±2%); lotti minimi/multipli = nessuno noto; riassortimenti/chase = non disponibili; perimetro = ${marketLabel}.`,
            `LIMITI BASE DATI: ST% a PP è un MINIMO di desiderabilità; il venduto è CENSURATO dalla disponibilità (rotture = domanda sottostimata).`,
            `TWIN-SET: 1 unità di vendita; variante (a) = 1 top (${fmtRatioIt(orderUnitsRatioVarA)}), variante (b) = 2 opzioni abbinamento (${fmtRatioIt(orderUnitsRatioVarB)}). Capispalla sempre separati.`,
          ];

  const methodologyLines: string[] =
    lang === 'en'
      ? [
          `ST% = full-price sold / purchased (${sellOutBaseUsed}); cells with ST% > 100% excluded (${stOver100Count}).`,
          `Implicit ST% = expected demand / draft order units; Relative Index = cell implicit ST% / total implicit ST% (<0.80 over-buy, >1.20 under-buy).`,
          `Confidence: High >= 30 purchased, Medium 10-29, Low < 10 (insufficient sample). Target Tops:Bottoms = weighted avg(1.67, hist ratio) [50% High / 25% Med / 0% Low].`,
          `Color Rule: Blu Navy = continuativo, Blu Elettrico/Azzurro = fashion accent. Reconciled with ${reconciliation?.attachedFilesCount ?? orderStats?.sourceFiles?.length ?? 1} source file(s): ${orderUnitsTotal} pcs / ${fmtEurIt(orderCostTotal, true)}.`,
        ]
      : lang === 'ru'
        ? [
            `ST% = продано по PP / закуплено (${sellOutBaseUsed}); строки с ST% > 100% исключены (${stOver100Count}).`,
            `Неявный ST% = ожидаемый спрос / заказ; Отн. индекс = ST% ячейки / общий ST% (<0,80 избыток, >1,20 дефицит).`,
            `Надёжность: Высокая >= 30, Средняя 10-29, Низкая < 10. Цель Tops:Bottoms = взвеш. ср.(1,67 и история) [50% Выс / 25% Сред / 0% Низ].`,
            `Цвета: Blu Navy = базовый, Blu Elettrico = акцент. Сверка с файлами (${reconciliation?.attachedFilesCount ?? orderStats?.sourceFiles?.length ?? 1}): ${orderUnitsTotal} шт. / ${fmtEurIt(orderCostTotal, true)}.`,
          ]
        : [
            `ST% PP = venduto a prezzo pieno / ${sellOutBaseUsed === 'stock' ? 'stock iniziale' : 'acquistato'}; celle con ST% > 100% escluse (${stOver100Count}).`,
            `ST% implicito = venduto atteso / unità nuovo ordine; Indice relativo = ST% cella / ST% totale (<0,80 sovra-acquisto; >1,20 sotto-acquisto).`,
            `Confidenza: Alta >= 30 acq., Media 10-29, Bassa < 10. Rapporto obiettivo Tops:Bottoms = media ponderata 1,67 vs storico (50% Alta / 25% Media).`,
            `Riconciliazione: ${reconciliation?.attachedFilesCount ?? orderStats?.sourceFiles?.length ?? 1} file ordine allegati (${orderUnitsTotal} pz · ${fmtEurIt(orderCostTotal, true)} a costo).`,
          ];

  const topModelsForCat = (cats: BlueprintCategory[]) =>
    allModelImpacts.filter((m) => cats.includes(m.category)).slice(0, 10);

  return {
    lang,
    meta: {
      season,
      storeCluster,
      clientProfile: 'Nessuno (default DNA Luisa Spagnoli)',
      budgetOtbCost: orderCostTotal,
      budgetTolerancePct: 2,
      minLotNote:
        lang === 'en'
          ? 'No known minimum lot / size multiple'
          : lang === 'ru'
            ? 'Ограничения минимального лота не заданы'
            : 'Nessun vincolo noto (dichiarato)',
      chaseNote:
        lang === 'en'
          ? 'Unavailable'
          : lang === 'ru'
            ? 'Недоступны'
            : 'Non disponibili',
      deliveryCalendarNote,
      historyWindowNote:
        sellOutFileName
          ? `${sellOutFileName}${soWeekPresent ? ' (con settimane vendita)' : ' (finestra non nota)'}`
          : lang === 'en'
            ? 'Unknown (no sell-out file)'
            : lang === 'ru'
              ? 'Не известна (нет файла Sell-Out)'
              : 'Non nota',
      expectedGrowthPct: 0,
      outerwearInTopBottom: false,
      valueBaseMode,
      valueBaseLabel,
      hasSellOut,
    },
    blockingAnomalies: blockingAnomalies.slice(0, 5),
    phase0: {
      isPartial: unclassifiedPct > 5 || !hasSellOut,
      unclassifiedUnits,
      unclassifiedPct,
      orderRows: orders.length,
      orderUnits: orderUnitsTotal,
      orderCostTotal,
      orderRetailTotal: orderHasRetail ? orderRetailTotal : null,
      zeroPriceRows,
      duplicateSkuCount,
      anomalousSizes: [...anomalousSizesSet],
      sellOutPresent: sellOutRows.length > 0,
      sellOutRows: sellOutRows.length,
      sellOutPurchased: soTotalPurchasedAll,
      sellOutSoldFullPrice: soTotalSoldAll,
      sellOutBaseUsed,
      stOver100Count,
      stOver100Units,
      otherAnomalies,
    },
    verdict: {
      overallRisk,
      overBuyHighMedCostPct,
      issueType,
      lines: verdictLines.slice(0, 5),
    },
    cruscotto,
    actions: actions.slice(0, 5),
    simulation: {
      appliedCount: lineAdjustments.size,
      before: beforeSnap,
      after: afterSnap,
      budgetDeltaEur,
      budgetDeltaPct,
      withinBudgetConstraint,
      recheckNote: withinBudgetConstraint
        ? lang === 'en'
          ? `Simulation respects ±2% OTB cost constraint (${fmtNumIt(budgetDeltaPct, 2)}%).`
          : lang === 'ru'
            ? `Симуляция соблюдает бюджетный лимит ±2% (${fmtNumIt(budgetDeltaPct, 2)}%).`
            : `Simulazione entro vincolo budget ±2% a costo (${fmtNumIt(budgetDeltaPct, 2)}%).`
        : lang === 'en'
          ? `Budget variance ${fmtNumIt(budgetDeltaPct, 2)}% exceeds ±2%: adjust integer lots.`
          : lang === 'ru'
            ? `Отклонение бюджета ${fmtNumIt(budgetDeltaPct, 2)}% превышает ±2%.`
            : `Scostamento budget ${fmtNumIt(budgetDeltaPct, 2)}% oltre ±2%: affinare lotti interi.`,
    },
    pillar1Categories: {
      rows: categoryRows,
      totalOrderUnits: orderUnitsTotal,
      totalOrderCost: orderCostTotal,
      totalOrderRetail: orderHasRetail ? orderRetailTotal : null,
      totalHistPurchased: validPurchasedTotal,
      totalHistSold: validSoldTotal,
      totalHistStPct: validPurchasedTotal > 0 ? (validSoldTotal / validPurchasedTotal) * 100 : null,
      totalExpectedDemand: validExpectedDemandTotal,
      totalImplicitStPct: overallImplicitSt !== null ? overallImplicitSt * 100 : null,
      ceremonyUnits,
      ceremonyCost,
      ceremonyPct,
      ceremonyRiskNote,
      topModels: allModelImpacts.slice(0, 10),
    },
    pillar2TopBottom: {
      benchmarkRatio,
      histUnitsRatio,
      histValueRatio,
      histConfidence,
      targetRatio,
      orderUnitsRatioVarA,
      orderUnitsRatioVarB,
      orderValueRatio,
      topsUnits,
      bottomsUnits,
      twinSetUnits,
      topsValue,
      bottomsValue,
      outerwearUnits,
      outerwearCost,
      statusVs167,
      statusVsTarget,
      valueStatusNote,
      rebalanceSuggestion,
      topModels: topModelsForCat(['TOPS', 'BOTTOMS']),
    },
    pillar3SizeCurve: {
      sections: sizeSections,
      stockouts: stockoutsList,
      topModels: allModelImpacts.slice(0, 10),
    },
    pillar4Colors: {
      hasDeliveryCalendar,
      continuativiCost,
      continuativiPct,
      modaCost,
      modaPct,
      metalliCost,
      families: colorFamilies,
      orphans: orphansList,
      coreContinuativiGaps,
      colorMappings: mappingExamples,
      topModels: allModelImpacts.slice(0, 10),
    },
    pillar5PriceArch: {
      calculable: priceArchCalculable,
      missingReason: priceArchMissingReason,
      histAvgRetail,
      orderAvgRetail,
      inflationPct,
      inflationAlert: inflationPct !== null && Math.abs(inflationPct) > 3,
      thresholds: macroThresholds,
      tiers: priceTierRows,
      totalHistPurchased: totalTierHistPurchased,
      totalHistSold: totalTierHistSold,
      totalHistStPct: totalTierHistStPct,
      entryLookNote,
      topModels: allModelImpacts.slice(0, 10),
    },
    section5Notes: {
      nonCalculable,
      toVerifyProducts: [...toVerifyProductsMap.values()],
      assumptions,
      colorMappingSummary: mappingExamples,
      methodologyLines,
    },
    revisedOrderLines,
  };
}
