import ExcelJS from 'exceljs';
import type {jsPDF} from 'jspdf';
import type {PmLang} from './pmI18n';
import {
  fmtEurIt,
  fmtNumIt,
  fmtPctIt,
  fmtRatioIt,
  type BlueprintConfidence,
  type BlueprintRiskLevel,
  type BlueprintStatus,
  type BlueprintTopModelImpact,
  type PmBlueprintReport,
} from './pmBlueprint';
import type {OrderReportReconciliation} from '../types/garderobe';

const NAVY_RGB: [number, number, number] = [27, 42, 74];
const CAMEL_RGB: [number, number, number] = [158, 124, 56];
const ESPRESSO_RGB: [number, number, number] = [43, 32, 24];
const MUTED_RGB: [number, number, number] = [110, 96, 84];
const CREAM_BG_RGB: [number, number, number] = [251, 248, 241];
const MATCHED_GREEN_RGB: [number, number, number] = [34, 120, 74];
const MISSING_RED_RGB: [number, number, number] = [185, 42, 42];
const AMBER_RGB: [number, number, number] = [180, 95, 16];
const BORDER_RGB: [number, number, number] = [220, 212, 198];
const TOTAL_ROW_RGB: [number, number, number] = [237, 227, 210];

export interface PdfFontSet {
  sans: string;
  serif: string;
  isUnicode: boolean;
}

const FONT_FILES = [
  {vfs: 'DejaVuSans.ttf', family: 'DejaVuSans', style: 'normal', path: '/fonts/DejaVuSans.ttf'},
  {vfs: 'DejaVuSans-Bold.ttf', family: 'DejaVuSans', style: 'bold', path: '/fonts/DejaVuSans-Bold.ttf'},
  {vfs: 'DejaVuSerif.ttf', family: 'DejaVuSerif', style: 'normal', path: '/fonts/DejaVuSerif.ttf'},
  {vfs: 'DejaVuSerif-Bold.ttf', family: 'DejaVuSerif', style: 'bold', path: '/fonts/DejaVuSerif-Bold.ttf'},
] as const;

let cachedFontsPromise: Promise<Record<string, string> | null> | null = null;

function uint8ToBase64(bytes: Uint8Array): string {
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const sub = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...sub);
  }
  if (typeof btoa === 'function') {
    return btoa(binary);
  }
  return Buffer.from(bytes).toString('base64');
}

async function loadUnicodeFontPayloads(): Promise<Record<string, string> | null> {
  if (cachedFontsPromise) return cachedFontsPromise;
  cachedFontsPromise = (async () => {
    const map: Record<string, string> = {};
    try {
      if (typeof window !== 'undefined' && typeof fetch === 'function') {
        const loaded = await Promise.all(
          FONT_FILES.map(async (f) => {
            const res = await fetch(f.path);
            if (!res.ok) throw new Error(`HTTP ${res.status} loading ${f.path}`);
            const buf = await res.arrayBuffer();
            return [f.vfs, uint8ToBase64(new Uint8Array(buf))] as const;
          }),
        );
        for (const [k, v] of loaded) map[k] = v;
        return map;
      }

      // Node / tsx test runtime fallback
      if (typeof process !== 'undefined' && process.versions?.node) {
        const fsModName = 'node:fs/promises';
        const pathModName = 'node:path';
        const fs = (await import(/* @vite-ignore */ fsModName)) as {
          readFile: (p: string) => Promise<Uint8Array>;
        };
        const path = (await import(/* @vite-ignore */ pathModName)) as {
          resolve: (...parts: string[]) => string;
        };
        for (const f of FONT_FILES) {
          const full = path.resolve(process.cwd(), 'public', f.path.replace(/^\//, ''));
          const bytes = await fs.readFile(full);
          map[f.vfs] = uint8ToBase64(bytes);
        }
        return map;
      }
      return null;
    } catch (err) {
      console.warn('Unicode TTF PDF font fallback to WinAnsi:', err);
      cachedFontsPromise = null;
      return null;
    }
  })();
  return cachedFontsPromise;
}

export async function ensurePdfUnicodeFonts(doc: jsPDF): Promise<PdfFontSet> {
  const payloads = await loadUnicodeFontPayloads();
  if (!payloads) {
    return {sans: 'helvetica', serif: 'times', isUnicode: false};
  }
  try {
    for (const f of FONT_FILES) {
      const b64 = payloads[f.vfs];
      if (!b64) return {sans: 'helvetica', serif: 'times', isUnicode: false};
      doc.addFileToVFS(f.vfs, b64);
      doc.addFont(f.vfs, f.family, f.style);
    }
    return {sans: 'DejaVuSans', serif: 'DejaVuSerif', isUnicode: true};
  } catch (err) {
    console.warn('Failed registering DejaVu fonts in jsPDF:', err);
    return {sans: 'helvetica', serif: 'times', isUnicode: false};
  }
}

interface BpCopy {
  headerTag: string;
  headerSubtitle: (season: string, scope: string, cluster: string) => string;
  dateLocale: string;
  reconBadgeOk: string;
  reconBadgeScope: string;
  reconBadgeDiff: string;
  reconStrip: (files: number, u: string, v: string, ordU: string, ordV: string) => string;
  blockingTitle: string;
  blockingNoneNote: string;
  phase0Title: string;
  phase0PartialBadge: string;
  phase0CompleteBadge: string;
  s1Title: string;
  riskLabels: Record<BlueprintRiskLevel, string>;
  issueLabels: {level: string; mix: string; solid: string};
  overBuyExp: string;
  kpiOtbBudget: string;
  kpiRetailTotal: string;
  kpiTopBottom: string;
  kpiColorMix: string;
  s2Title: string;
  cruscottoCols: [string, string, string, string, string, string, string];
  sectionLabels: {category: string; ratio: string; priceTier: string};
  statusLabels: Record<BlueprintStatus, string>;
  confLabels: Record<BlueprintConfidence, string>;
  s3Title: string;
  noActionsMsg: string;
  actionCols: [string, string, string, string, string, string, string];
  simTitle: string;
  simCols: [string, string, string, string];
  simRows: {
    units: string;
    cost: string;
    retail: string;
    tbUnits: string;
    tbValue: string;
    topTier: string;
  };
  s4Title: string;
  p1Title: string;
  p1Cols: [string, string, string, string, string, string, string, string, string];
  totalRow: string;
  p1CeremonyAlert: string;
  topModelsTitle: (ctx: string) => string;
  topModelCols: [string, string, string, string, string, string, string];
  p2Title: string;
  p2Cols: [string, string];
  p2Metrics: {
    benchmark: string;
    histUnits: string;
    histValue: string;
    targetWeighted: string;
    ordVarA: string;
    ordVarB: string;
    ordValue: string;
    outerwearSep: string;
  };
  p3Title: string;
  p3StockoutsTitle: string;
  p3NoStockouts: string;
  p3FitSummary: (reg: number, over: number, slim: number) => string;
  p3SizeCols: [string, string, string, string, string, string, string, string, string];
  p3StockCols: [string, string, string, string, string, string];
  p3Priority8w: string;
  p4Title: string;
  p4SplitSummary: (cPct: string, cVal: string, mPct: string, mVal: string, metVal: string) => string;
  p4Cols: [string, string, string, string, string, string, string, string, string, string];
  p4OrphansTitle: string;
  p4NoOrphans: string;
  p4MitigantYes: string;
  p4CoreGapsTitle: string;
  p5Title: string;
  p5NotCalcTitle: string;
  p5ThresholdsTitle: string;
  p5ThreshCols: [string, string, string, string];
  p5TierCols: [string, string, string, string, string, string, string, string];
  s5Title: string;
  s5NonCalc: string;
  s5ToVerify: string;
  s5Assumptions: string;
  s5Mappings: string;
  s5Methods: string;
  s6Title: string;
  s6ExcelNote: (filename: string, lines: number, dUnits: number, dCost: string) => string;
  reconSectionTitle: string;
  reconVerdictOk: string;
  reconVerdictScope: (attU: string, attV: string, ordU: string, ordV: string) => string;
  reconVerdictDiff: (dU: number, dV: string) => string;
  reconFileCols: [string, string, string, string, string, string];
  reconFileTotalLabel: (n: number) => string;
  reconParityCols: [string, string, string, string, string, string];
  reconAttachedRow: (n: number) => string;
  reconBlueprintRow: string;
  reconIdentical: string;
  reconDiff: string;
  unitLbl: string;
  actionsTotalLabel: (n: number) => string;
  p5AvgRetail: (hist: string, ord: string, delta: string) => string;
  yes: string;
  no: string;
}

const BP_COPY: Record<PmLang, BpCopy> = {
  it: {
    headerTag: 'Product Manager · Blueprint Merchandising',
    headerSubtitle: (season, scope, cluster) =>
      `STAGIONE: ${season}  ·  PERIMETRO: ${scope}  ·  NEGOZIO/CLUSTER: ${cluster}`,
    dateLocale: 'it-IT',
    reconBadgeOk: 'IDENTICO (0 SCOSTAMENTI)',
    reconBadgeScope: 'FILTRO AREA ATTIVO',
    reconBadgeDiff: 'DISCREPANZA',
    reconStrip: (files, u, v, ordU, ordV) =>
      `CHECK TOTALI: File allegati (${files}): ${u} pz · ${v} (costo)  |  Report Blueprint: ${ordU} pz · ${ordV}`,
    blockingTitle: 'ANOMALIE BLOCCANTI (>10% DEI DATI)',
    blockingNoneNote: 'Nessuna anomalia bloccante rilevata (>10% dei dati). Base dati coerente.',
    phase0Title: '0. Audit Iniziale File & Qualità Dati (Fase 0)',
    phase0PartialBadge: 'COPERTURA PARZIALE',
    phase0CompleteBadge: 'AUDIT COMPLETO',
    s1Title: '1. Verdetto del Product Manager',
    riskLabels: {low: 'RISCHIO BASSO', medium: 'RISCHIO MEDIO', high: 'RISCHIO ALTO'},
    issueLabels: {
      level: 'PROBLEMA DI LIVELLO (>+10%)',
      mix: 'PROBLEMA DI MIX',
      solid: 'ORDINE SOLIDO / BILANCIATO',
    },
    overBuyExp: 'Costo esposto in sovra-acquisto (conf. >= Media):',
    kpiOtbBudget: 'Budget OTB (a Costo)',
    kpiRetailTotal: 'Valore Retail Totale',
    kpiTopBottom: 'Tops : Bottoms (Unità)',
    kpiColorMix: 'Mix Continuativi / Moda',
    s2Title: '2. Cruscotto Comparativo (Storico PP vs. Nuovo Ordine)',
    cruscottoCols: [
      'Voce / Metrica',
      'Storico PP %',
      'Ordine %',
      'Delta',
      'ST% Impl.',
      'Stato',
      'Confidenza',
    ],
    sectionLabels: {
      category: 'CATEGORIA',
      ratio: 'RAPPORTO TOPS:BOTTOMS',
      priceTier: 'FASCIA PREZZO (RETAIL)',
    },
    statusLabels: {ok: 'OK', over: 'SOVRA', under: 'SOTTO', na: 'N/D'},
    confLabels: {high: 'Alta', medium: 'Media', low: 'Bassa', na: 'N/D'},
    s3Title: "3. Piano d'Azione per il Buyer (max 5) & Simulazione PRIMA / DOPO",
    noActionsMsg: 'Ordine coerente con i benchmark: nessuna correzione correttiva obbligatoria richiesta.',
    actionCols: [
      '#',
      'Azione Imperativa & Supporto Dati',
      'Delta Pz',
      'Delta € Costo',
      'Delta € Retail',
      'Rischio se Ignorato',
      'Conf.',
    ],
    simTitle: 'Simulazione PRIMA vs. DOPO (a budget neutro ±2% a costo)',
    simCols: ['Metrica', 'PRIMA (Bozza)', 'DOPO (Proposta)', 'Variazione'],
    simRows: {
      units: 'Pezzi Totali',
      cost: 'Budget OTB a Costo (€)',
      retail: 'Valore Retail (€)',
      tbUnits: 'Tops : Bottoms (Unità)',
      tbValue: 'Tops : Bottoms (Valore)',
      topTier: 'Quota Fascia Top (% retail)',
    },
    s4Title: '4. Analisi di Dettaglio per Pilastro',
    p1Title: '4.1 Pilastro Categorie & Rischio Occasione/Cerimonia',
    p1Cols: [
      'Categoria',
      'Acq. PP',
      'Vend. PP',
      'ST% PP',
      'Ordine Pz',
      'Peso %',
      'Costo €',
      'ST% Impl.',
      'Stato',
    ],
    totalRow: 'TOTALE',
    p1CeremonyAlert: 'Presidio Occasione/Cerimonia:',
    topModelsTitle: (ctx) => `Primi 10 Modelli per Impatto € a Costo — ${ctx}`,
    topModelCols: ['Style #', 'Modello / Colore', 'Cat.', 'Pezzi', 'Costo €', 'ST% / Impl.', 'Indice'],
    p2Title: '4.2 Pilastro Rapporto Tops : Bottoms (Capispalla Sempre Esclusi)',
    p2Cols: ['Indicatore', 'Valore / Diagnosi'],
    p2Metrics: {
      benchmark: 'Benchmark DNA Luisa Spagnoli',
      histUnits: 'Storico Unità PP (con confidenza)',
      histValue: 'Storico Valore PP',
      targetWeighted: 'Rapporto Obiettivo Ponderato (50% Alta / 25% Media)',
      ordVarA: 'Ordine Unità — Variante (a) Twin-set = 1 Top',
      ordVarB: 'Ordine Unità — Variante (b) Twin-set = 2 Top',
      ordValue: 'Ordine Valore (Retail/Costo) + Divergenza',
      outerwearSep: 'CAPISPALLA / GIACCHE (Esclusi dal calcolo)',
    },
    p3Title: '4.3 Pilastro Curva Taglie per Categoria & Rotture di Stock',
    p3StockoutsTitle: 'Taglie in Stockout (ST% >= 80% & Acq. >= 10, domanda attesa x1,15 ASSUNZIONE)',
    p3NoStockouts: 'Nessuno stockout con soglia ST% >= 80% e >= 10 pz acquistati rilevato.',
    p3FitSummary: (reg, over, slim) => `Distribuzione Fit — Regular: ${reg} pz · Oversize: ${over} pz · Slim: ${slim} pz`,
    p3SizeCols: [
      'Taglia',
      'Acq. PP',
      'Vend. PP',
      'ST% PP',
      'Target %',
      'Ord. Pz',
      'Ord. %',
      'Delta pp',
      'Indice',
    ],
    p3StockCols: ['Categoria', 'Taglia', 'Acquistato', 'Venduto PP', 'ST% PP', 'Priorità'],
    p3Priority8w: 'ALTA (<=8 sett.)',
    p4Title: '4.4 Pilastro Colori & Pacchetti (Continuativi vs. Moda & Orfani)',
    p4SplitSummary: (cPct, cVal, mPct, mVal, metVal) =>
      `Mix a Costo — Continuativi: ${cPct} (${cVal})  ·  Moda/Accento: ${mPct} (${mVal})  ·  Metalli/Acc.: ${metVal}`,
    p4Cols: [
      'Famiglia Colore',
      'Tipo',
      'Acq. PP',
      'Vend. PP',
      'ST% PP',
      'Mod.',
      'Cat.',
      'Pz Ord.',
      'Costo €',
      'Stato',
    ],
    p4OrphansTitle: 'Colori Moda Orfani (1 modello o 1 sola categoria per consegna/ordine)',
    p4NoOrphans: 'Nessun colore moda orfano isolato rilevato.',
    p4MitigantYes: 'Mitigato da neutro abbinabile',
    p4CoreGapsTitle: 'Mancanze su Colori Continuativi Core:',
    p5Title: '4.5 Pilastro Architettura Prezzi (Terzili Retail sul Venduto PP)',
    p5NotCalcTitle: 'NON CALCOLABILE',
    p5ThresholdsTitle: 'Soglie Terzili Retail per Macro-Categoria (€ Retail)',
    p5ThreshCols: ['Macro-Categoria', 'Soglia Entry (max)', 'Soglia Core (max)', 'Venduti PP base'],
    p5TierCols: ['Fascia', 'Storico %', 'ST% PP', 'Pz Ord.', 'Ordine %', 'Costo €', 'Delta pp', 'Stato'],
    s5Title: '5. Dati Non Calcolabili, Assunzioni e Note Metodologiche',
    s5NonCalc: 'Campi o Metriche Non Calcolabili',
    s5ToVerify: 'Prodotti classificati "DA VERIFICARE"',
    s5Assumptions: 'Default Applicati & Assunzioni Dichiarate (confidenza max Media)',
    s5Mappings: 'Esempi Mapping Colori (max 10 righe)',
    s5Methods: 'Formule Chiave & Riconciliazione (max 10 righe)',
    s6Title: '6. File Ordine Rivisto & Check Integrità Totali',
    s6ExcelNote: (filename, lines, dUnits, dCost) =>
      `File Excel generato dal pulsante dedicato: ${filename} (fogli "Ordine" e "Simulazione" — ${lines} righe SKU, delta netto simulato ${dUnits >= 0 ? '+' : ''}${dUnits} pz / ${dCost} a costo).`,
    reconSectionTitle: 'Check Integrità Totali: File Allegati vs. Report Blueprint',
    reconVerdictOk:
      'ESITO: IDENTICO AL 100% — Pezzi e importo a costo nel report corrispondono esattamente ai file allegati (0 scostamenti).',
    reconVerdictScope: (attU, attV, ordU, ordV) =>
      `ESITO: PERIMETRO IDENTICO (FILTRO AREA ATTIVO) — File allegati: ${attU} pz (${attV}) | Perimetro attivo: ${ordU} pz (${ordV}).`,
    reconVerdictDiff: (dU, dV) =>
      `ESITO: DISCREPANZA RILEVATA — Scostamento rispetto ai file allegati: ${dU >= 0 ? '+' : ''}${dU} pz / ${dV}.`,
    reconFileCols: ['File Ordine Allegato', 'Righe', 'Pezzi', 'Costo €', 'Tot. Dichiarato', 'Check'],
    reconFileTotalLabel: (n) => `TOTALE FILE ALLEGATI (${n})`,
    reconParityCols: ['Sezione del Report', 'Pezzi', 'Importo Costo €', 'Delta Pz', 'Delta €', 'Esito'],
    reconAttachedRow: (n) => `File Ordine Allegati (${n})`,
    reconBlueprintRow: 'Report Blueprint PM (Tutti i Pilastri)',
    reconIdentical: 'IDENTICO',
    reconDiff: 'DIFF',
    unitLbl: 'pz',
    actionsTotalLabel: (n) => `TOTALE Azioni (${n})`,
    p5AvgRetail: (hist, ord, delta) =>
      `Retail medio — Storico PP: ${hist}  ·  Nuovo Ordine: ${ord}  ·  Variazione: ${delta}`,
    yes: 'Sì',
    no: 'No',
  },

  en: {
    headerTag: 'Product Manager · Merchandising Blueprint',
    headerSubtitle: (season, scope, cluster) =>
      `SEASON: ${season}  ·  SCOPE: ${scope}  ·  STORE/CLUSTER: ${cluster}`,
    dateLocale: 'en-GB',
    reconBadgeOk: 'IDENTICAL (0 VARIANCE)',
    reconBadgeScope: 'SCOPE FILTERED',
    reconBadgeDiff: 'DISCREPANCY',
    reconStrip: (files, u, v, ordU, ordV) =>
      `TOTALS CHECK: Attached (${files} files): ${u} pcs · ${v} (cost)  |  Blueprint Report: ${ordU} pcs · ${ordV}`,
    blockingTitle: 'BLOCKING DATA ANOMALIES (>10% OF DATA)',
    blockingNoneNote: 'No blocking data anomalies detected (>10% of data). Dataset integrity verified.',
    phase0Title: '0. Initial File Audit & Data Quality (Phase 0)',
    phase0PartialBadge: 'PARTIAL COVERAGE',
    phase0CompleteBadge: 'AUDIT COMPLETE',
    s1Title: '1. Product Manager Verdict',
    riskLabels: {low: 'LOW RISK', medium: 'MEDIUM RISK', high: 'HIGH RISK'},
    issueLabels: {
      level: 'VOLUME LEVEL ISSUE (>+10%)',
      mix: 'MIX ISSUE',
      solid: 'SOLID / BALANCED ORDER',
    },
    overBuyExp: 'Cost exposed in over-buying (>= Med. conf.):',
    kpiOtbBudget: 'OTB Budget (at Cost)',
    kpiRetailTotal: 'Total Retail Value',
    kpiTopBottom: 'Tops : Bottoms (Units)',
    kpiColorMix: 'Continuative / Fashion Mix',
    s2Title: '2. Comparative Dashboard (Historical FP vs. New Order)',
    cruscottoCols: [
      'Item / Metric',
      'Hist. FP %',
      'Order %',
      'Delta',
      'Impl. ST%',
      'Status',
      'Confidence',
    ],
    sectionLabels: {
      category: 'CATEGORY',
      ratio: 'TOPS:BOTTOMS RATIO',
      priceTier: 'PRICE TIER (RETAIL)',
    },
    statusLabels: {ok: 'OK', over: 'OVER', under: 'UNDER', na: 'N/A'},
    confLabels: {high: 'High', medium: 'Med', low: 'Low', na: 'N/A'},
    s3Title: '3. Buyer Action Plan (max 5) & BEFORE / AFTER Simulation',
    noActionsMsg: 'Draft order aligns with historical benchmarks: no mandatory corrective edits required.',
    actionCols: [
      '#',
      'Imperative Action & Supporting Data',
      'Delta Pcs',
      'Delta € Cost',
      'Delta € Retail',
      'Risk if Skipped',
      'Conf.',
    ],
    simTitle: 'BEFORE vs. AFTER Simulation (Budget-Neutral ±2% at Cost)',
    simCols: ['Metric', 'BEFORE (Draft)', 'AFTER (Proposed)', 'Variance'],
    simRows: {
      units: 'Total Units',
      cost: 'OTB Budget at Cost (€)',
      retail: 'Retail Value (€)',
      tbUnits: 'Tops : Bottoms (Units)',
      tbValue: 'Tops : Bottoms (Value)',
      topTier: 'Top Price Tier Share (% retail)',
    },
    s4Title: '4. Detailed Pillar Analysis',
    p1Title: '4.1 Categories & Occasion/Ceremony Risk',
    p1Cols: [
      'Category',
      'Purch. FP',
      'Sold FP',
      'Hist ST%',
      'Order Pcs',
      'Weight %',
      'Cost €',
      'Impl. ST%',
      'Status',
    ],
    totalRow: 'TOTAL',
    p1CeremonyAlert: 'Occasion/Ceremony Watch:',
    topModelsTitle: (ctx) => `Top 10 Styles by € Cost Impact — ${ctx}`,
    topModelCols: ['Style #', 'Style / Color', 'Cat.', 'Units', 'Cost €', 'ST% / Impl.', 'Index'],
    p2Title: '4.2 Tops : Bottoms Ratio (Outerwear Always Excluded)',
    p2Cols: ['Metric', 'Value / Diagnosis'],
    p2Metrics: {
      benchmark: 'Luisa Spagnoli DNA Benchmark',
      histUnits: 'Historical Units FP (with confidence)',
      histValue: 'Historical Value FP',
      targetWeighted: 'Weighted Target Ratio (50% High / 25% Med)',
      ordVarA: 'Order Units — Variant (a) Twin-set = 1 Top',
      ordVarB: 'Order Units — Variant (b) Twin-set = 2 Tops',
      ordValue: 'Order Value (Retail/Cost) + Divergence',
      outerwearSep: 'OUTERWEAR / JACKETS (Excluded from ratio)',
    },
    p3Title: '4.3 Size Curve by Category & Stockouts',
    p3StockoutsTitle: 'Stockout Sizes (ST% >= 80% & Purch. >= 10, expected demand x1.15 ASSUMPTION)',
    p3NoStockouts: 'No stockouts detected at threshold ST% >= 80% and >= 10 purchased pcs.',
    p3FitSummary: (reg, over, slim) => `Fit Breakdown — Regular: ${reg} pcs · Oversize: ${over} pcs · Slim: ${slim} pcs`,
    p3SizeCols: [
      'Size',
      'Purch.',
      'Sold FP',
      'Hist ST%',
      'Target %',
      'Order Pcs',
      'Order %',
      'Delta pp',
      'Index',
    ],
    p3StockCols: ['Category', 'Size', 'Purchased', 'Sold FP', 'Hist ST%', 'Priority'],
    p3Priority8w: 'HIGH (<=8 wks)',
    p4Title: '4.4 Colors & Packages (Continuative vs. Fashion & Orphans)',
    p4SplitSummary: (cPct, cVal, mPct, mVal, metVal) =>
      `Cost Mix — Continuative: ${cPct} (${cVal})  ·  Fashion/Accent: ${mPct} (${mVal})  ·  Metals/Acc.: ${metVal}`,
    p4Cols: [
      'Color Family',
      'Type',
      'Purch.',
      'Sold FP',
      'Hist ST%',
      'Styles',
      'Cat.',
      'Order Pcs',
      'Cost €',
      'Status',
    ],
    p4OrphansTitle: 'Orphan Fashion Colors (1 style or 1 category per delivery/order)',
    p4NoOrphans: 'No isolated orphan fashion colors detected.',
    p4MitigantYes: 'Mitigated by neutral pairing',
    p4CoreGapsTitle: 'Core Continuative Gaps:',
    p5Title: '4.5 Price Architecture (Retail Tertiles on Full-Price Sold)',
    p5NotCalcTitle: 'NON-CALCULABLE',
    p5ThresholdsTitle: 'Retail Tertile Thresholds by Macro-Category (€ Retail)',
    p5ThreshCols: ['Macro-Category', 'Entry Max', 'Core Max', 'Historical Sold Pcs'],
    p5TierCols: ['Tier', 'Hist. %', 'Hist ST%', 'Ord. Pcs', 'Order %', 'Cost €', 'Delta pp', 'Status'],
    s5Title: '5. Non-Calculable Metrics, Assumptions & Methodology',
    s5NonCalc: 'Non-Calculable Fields / Metrics',
    s5ToVerify: 'Products Flagged "TO VERIFY"',
    s5Assumptions: 'Applied Defaults & Explicit Assumptions (max Medium confidence)',
    s5Mappings: 'Color Mapping Examples (max 10 lines)',
    s5Methods: 'Key Formulas & Reconciliation (max 10 lines)',
    s6Title: '6. Revised Order File & Totals Integrity Check',
    s6ExcelNote: (filename, lines, dUnits, dCost) =>
      `Excel file via dedicated export button: ${filename} (sheets "Ordine" & "Simulazione" — ${lines} SKU rows, net simulated delta ${dUnits >= 0 ? '+' : ''}${dUnits} pcs / ${dCost} at cost).`,
    reconSectionTitle: 'Totals Integrity Check: Attached Files vs. Blueprint Report',
    reconVerdictOk:
      'VERDICT: 100% IDENTICAL — Report units and wholesale cost match attached order files with zero variance.',
    reconVerdictScope: (attU, attV, ordU, ordV) =>
      `VERDICT: SCOPE IDENTICAL (MARKET FILTER ACTIVE) — Attached: ${attU} pcs (${attV}) | Active scope: ${ordU} pcs (${ordV}).`,
    reconVerdictDiff: (dU, dV) =>
      `VERDICT: DISCREPANCY DETECTED — Variance vs. attached files: ${dU >= 0 ? '+' : ''}${dU} pcs / ${dV}.`,
    reconFileCols: ['Attached Order File', 'Rows', 'Units', 'Cost €', 'Declared File Total', 'Check'],
    reconFileTotalLabel: (n) => `TOTAL ATTACHED FILES (${n})`,
    reconParityCols: ['Report Section', 'Units', 'Cost €', 'Delta Pcs', 'Delta €', 'Outcome'],
    reconAttachedRow: (n) => `Attached Order Files (${n})`,
    reconBlueprintRow: 'Blueprint PM Report (All Pillars)',
    reconIdentical: 'IDENTICAL',
    reconDiff: 'DIFF',
    unitLbl: 'pcs',
    actionsTotalLabel: (n) => `TOTAL Actions (${n})`,
    p5AvgRetail: (hist, ord, delta) =>
      `Average Retail — Hist. FP: ${hist}  ·  New Order: ${ord}  ·  Variance: ${delta}`,
    yes: 'Yes',
    no: 'No',
  },

  ru: {
    headerTag: 'Product Manager · Мерчандайзинг-Блупринт',
    headerSubtitle: (season, scope, cluster) =>
      `СЕЗОН: ${season}  ·  ПЕРИМЕТР: ${scope}  ·  МАГАЗИН/КЛАСТЕР: ${cluster}`,
    dateLocale: 'ru-RU',
    reconBadgeOk: 'СОВПАДАЕТ (0 ОТКЛ.)',
    reconBadgeScope: 'ФИЛЬТР ПЕРИМЕТРА',
    reconBadgeDiff: 'РАСХОЖДЕНИЕ',
    reconStrip: (files, u, v, ordU, ordV) =>
      `СВЕРКА ИТОГОВ: Файлы (${files}): ${u} шт. · ${v} (себест.)  |  Отчёт: ${ordU} шт. · ${ordV}`,
    blockingTitle: 'БЛОКИРУЮЩИЕ АНОМАЛИИ (>10% ДАННЫХ)',
    blockingNoneNote: 'Блокирующих аномалий (>10% данных) не выявлено. Целостность базы подтверждена.',
    phase0Title: '0. Первичный аудит файлов и качества данных (Фаза 0)',
    phase0PartialBadge: 'ЧАСТИЧНОЕ ПОКРЫТИЕ',
    phase0CompleteBadge: 'АУДИТ ЗАВЕРШЁН',
    s1Title: '1. Вердикт Product Manager',
    riskLabels: {low: 'НИЗКИЙ РИСК', medium: 'СРЕДНИЙ РИСК', high: 'ВЫСОКИЙ РИСК'},
    issueLabels: {
      level: 'ПРОБЛЕМА ОБЪЁМА (>+10%)',
      mix: 'ПЕРЕКОС МИКСА',
      solid: 'СБАЛАНСИРОВАННЫЙ ЗАКАЗ',
    },
    overBuyExp: 'Доля себестоимости в перезакупе (надёжн. >= Сред.):',
    kpiOtbBudget: 'Бюджет OTB (Себест.)',
    kpiRetailTotal: 'Общая розница (Retail)',
    kpiTopBottom: 'Топы : Низы (Шт.)',
    kpiColorMix: 'Базовые / Модные цвета',
    s2Title: '2. Сравнительный дашборд (История PP vs. Новый заказ)',
    cruscottoCols: [
      'Показатель',
      'История PP %',
      'Заказ %',
      'Дельта',
      'Неявн. ST%',
      'Статус',
      'Надёжность',
    ],
    sectionLabels: {
      category: 'КАТЕГОРИЯ',
      ratio: 'СООТНОШЕНИЕ TOPS:BOTTOMS',
      priceTier: 'ЦЕНОВОЙ СЕГМЕНТ (RETAIL)',
    },
    statusLabels: {ok: 'OK', over: 'ИЗБЫТ.', under: 'ДЕФИЦ.', na: 'Н/Д'},
    confLabels: {high: 'Выс.', medium: 'Сред.', low: 'Низ.', na: 'Н/Д'},
    s3Title: '3. План действий для байера (до 5) и Симуляция ДО / ПОСЛЕ',
    noActionsMsg: 'Черновик заказа соответствует бенчмаркам: обязательных корректировок не требуется.',
    actionCols: [
      '#',
      'Императивное действие и обоснование',
      'Дельта Шт.',
      'Дельта € Себ.',
      'Дельта € Розн.',
      'Риск при пропуске',
      'Надёж.',
    ],
    simTitle: 'Симуляция ДО и ПОСЛЕ (в рамках бюджета ±2% по себестоимости)',
    simCols: ['Показатель', 'ДО (Черновик)', 'ПОСЛЕ (План)', 'Изменение'],
    simRows: {
      units: 'Всего штук',
      cost: 'Бюджет OTB по себестоимости (€)',
      retail: 'Розничная стоимость (€)',
      tbUnits: 'Tops : Bottoms (Штуки)',
      tbValue: 'Tops : Bottoms (Стоимость)',
      topTier: 'Доля сегмента Top (% Retail)',
    },
    s4Title: '4. Анализ по 5 ключевым опорам (Pillars)',
    p1Title: '4.1 Категории и риск вечерней / торжественной группы',
    p1Cols: [
      'Категория',
      'Закуп PP',
      'Прод. PP',
      'ST% PP',
      'Заказ Шт.',
      'Вес %',
      'Себест. €',
      'Неяв. ST%',
      'Статус',
    ],
    totalRow: 'ИТОГО',
    p1CeremonyAlert: 'Контроль Cerimonia / Повод:',
    topModelsTitle: (ctx) => `Топ-10 моделей по сумме себестоимости (€) — ${ctx}`,
    topModelCols: ['Артикул', 'Модель / Цвет', 'Кат.', 'Шт.', 'Себест. €', 'ST% / Неяв.', 'Индекс'],
    p2Title: '4.2 Соотношение Tops : Bottoms (Верхняя одежда всегда исключена)',
    p2Cols: ['Показатель', 'Значение / Диагноз'],
    p2Metrics: {
      benchmark: 'Бенчмарк ДНК Luisa Spagnoli',
      histUnits: 'История в штуках PP (с надёжностью)',
      histValue: 'История в стоимости PP',
      targetWeighted: 'Взвешенная цель (50% Выс. / 25% Сред.)',
      ordVarA: 'Заказ в штуках — Вариант (а) Twin-set = 1 Верх',
      ordVarB: 'Заказ в штуках — Вариант (б) Twin-set = 2 Верха',
      ordValue: 'Заказ в стоимости (Retail/Себест.) и расхождение',
      outerwearSep: 'ВЕРХНЯЯ ОДЕЖДА / ЖАКЕТЫ (Отдельно от расчёта)',
    },
    p3Title: '4.3 Размерные кривые по категориям и дефициты (Stockouts)',
    p3StockoutsTitle: 'Выбитые размеры (ST% >= 80% и закуп >= 10, спрос x1,15 ДОПУЩЕНИЕ)',
    p3NoStockouts: 'Дефицитов с порогом ST% >= 80% и закупом >= 10 шт. не обнаружено.',
    p3FitSummary: (reg, over, slim) => `Посадка (Fit) — Regular: ${reg} шт. · Oversize: ${over} шт. · Slim: ${slim} шт.`,
    p3SizeCols: [
      'Размер',
      'Закуп',
      'Прод. PP',
      'ST% PP',
      'Цель %',
      'Заказ Шт.',
      'Заказ %',
      'Дельта пп',
      'Индекс',
    ],
    p3StockCols: ['Категория', 'Размер', 'Закуплено', 'Продано PP', 'ST% PP', 'Приоритет'],
    p3Priority8w: 'ВЫСОКИЙ (<=8 нед.)',
    p4Title: '4.4 Цвета и пакеты (Базовые vs. Модные и цвета-сироты)',
    p4SplitSummary: (cPct, cVal, mPct, mVal, metVal) =>
      `Структура себест. — Базовые: ${cPct} (${cVal})  ·  Модные/Акцент: ${mPct} (${mVal})  ·  Металлы/Аксесс.: ${metVal}`,
    p4Cols: [
      'Семейство цвета',
      'Тип',
      'Закуп',
      'Прод. PP',
      'ST% PP',
      'Мод.',
      'Кат.',
      'Заказ Шт.',
      'Себест. €',
      'Статус',
    ],
    p4OrphansTitle: 'Изолированные модные цвета-сироты (1 модель или 1 категория на поставку/заказ)',
    p4NoOrphans: 'Изолированных модных цветов-сирот не обнаружено.',
    p4MitigantYes: 'Смягчено базовым компаньоном',
    p4CoreGapsTitle: 'Пробелы в ключевых базовых цветах:',
    p5Title: '4.5 Ценовая архитектура (Тертили Retail по продажам PP)',
    p5NotCalcTitle: 'НЕ РАССЧИТЫВАЕТСЯ',
    p5ThresholdsTitle: 'Пороги тертелей Retail по макро-категориям (€ Retail)',
    p5ThreshCols: ['Макро-категория', 'Граница Entry (макс)', 'Граница Core (макс)', 'Продажи PP (шт.)'],
    p5TierCols: ['Сегмент', 'Ист. %', 'ST% PP', 'Заказ Шт.', 'Заказ %', 'Себест. €', 'Дельта пп', 'Статус'],
    s5Title: '5. Нерассчитываемые данные, допущения и методология',
    s5NonCalc: 'Нерассчитываемые поля и показатели',
    s5ToVerify: 'Товары со статусом «ТРЕБУЕТ ПРОВЕРКИ»',
    s5Assumptions: 'Значения по умолчанию и допущения (макс. Средняя надёжность)',
    s5Mappings: 'Примеры маппинга цветов (до 10 строк)',
    s5Methods: 'Ключевые формулы и сверка итогов (до 10 строк)',
    s6Title: '6. Пересмотренный файл заказа и Сверка итогов',
    s6ExcelNote: (filename, lines, dUnits, dCost) =>
      `Файл Excel экспортируется отдельной кнопкой: ${filename} (листы «Ordine» и «Simulazione» — ${lines} строк SKU, нетто-изменение ${dUnits >= 0 ? '+' : ''}${dUnits} шт. / ${dCost} по себест.).`,
    reconSectionTitle: 'Сверка целостности итогов: Файлы заказа vs. Отчёт',
    reconVerdictOk:
      'ИТОГ: СОВПАДЕНИЕ 100% — Количество штук и себестоимость в отчёте полностью совпадают с прикреплёнными файлами (0 расхождений).',
    reconVerdictScope: (attU, attV, ordU, ordV) =>
      `ИТОГ: ПЕРИМЕТР СОВПАДАЕТ (АКТИВЕН ФИЛЬТР) — В файлах: ${attU} шт. (${attV}) | В текущем периметре: ${ordU} шт. (${ordV}).`,
    reconVerdictDiff: (dU, dV) =>
      `ИТОГ: ОБНАРУЖЕНО РАСХОЖДЕНИЕ — Отклонение от файлов: ${dU >= 0 ? '+' : ''}${dU} шт. / ${dV}.`,
    reconFileCols: ['Файл заказа', 'Строк', 'Штук', 'Себест. €', 'Итого в файле', 'Сверка'],
    reconFileTotalLabel: (n) => `ИТОГО ПО ФАЙЛАМ (${n})`,
    reconParityCols: ['Раздел отчёта', 'Штук', 'Себестоимость €', 'Дельта Шт.', 'Дельта €', 'Статус'],
    reconAttachedRow: (n) => `Прикреплённые файлы заказа (${n})`,
    reconBlueprintRow: 'Отчёт Blueprint PM (Все разделы)',
    reconIdentical: 'СОВПАДАЕТ',
    reconDiff: 'ОТКЛ.',
    unitLbl: 'шт.',
    actionsTotalLabel: (n) => `ИТОГО Действий (${n})`,
    p5AvgRetail: (hist, ord, delta) =>
      `Средний Retail — История PP: ${hist}  ·  Новый заказ: ${ord}  ·  Изменение: ${delta}`,
    yes: 'Да',
    no: 'Нет',
  },
};

function sanitizeRetailerFileBase(retailerName?: string): string {
  return (retailerName || '')
    .replace(/[\\/:*?"<>|\u0000-\u001f]+/g, ' ')
    .replace(/\s+/g, ' ')
    .replace(/^\.+|\.+$/g, '')
    .trim();
}

export function buildBlueprintPdfFilename(
  retailerName: string | undefined,
  marketLabel: string,
): string {
  const cleanedRetailer = sanitizeRetailerFileBase(retailerName);
  if (cleanedRetailer) return `${cleanedRetailer}.pdf`;
  const slug =
    marketLabel
      .toLowerCase()
      .replace(/[^a-z0-9._-]+/g, '-')
      .replace(/^-+|-+$/g, '') || 'all';
  return `garderobe-product-manager-${slug}.pdf`;
}

export function buildRevisedOrderExcelFilename(retailerName?: string): string {
  const cleanedRetailer = sanitizeRetailerFileBase(retailerName);
  return cleanedRetailer
    ? `${cleanedRetailer}_ordine_rivisto.xlsx`
    : 'ordine_rivisto.xlsx';
}

function drawBlueprintHeader(
  doc: jsPDF,
  fonts: PdfFontSet,
  copy: BpCopy,
  blueprint: PmBlueprintReport,
  marketLabel: string,
  retailerName?: string,
) {
  doc.setFillColor(...NAVY_RGB);
  doc.rect(0, 0, 210, 28, 'F');

  doc.setTextColor(251, 249, 245);
  doc.setFont(fonts.serif, 'normal');
  const leftTitle = `Garderobe · ${copy.headerTag}`;
  const hasRetailer = Boolean(retailerName?.trim());
  const maxLeftW = hasRetailer ? 118 : 180;
  let leftFontSize = hasRetailer ? 13 : 14.5;
  doc.setFontSize(leftFontSize);
  while (leftFontSize > 10 && doc.getTextWidth(leftTitle) > maxLeftW) {
    leftFontSize -= 0.5;
    doc.setFontSize(leftFontSize);
  }
  doc.text(leftTitle, 14, 12.2);

  if (hasRetailer) {
    const cleanRetailer = retailerName!.trim();
    const leftEnd = 14 + doc.getTextWidth(leftTitle) + 6;
    const availRightW = Math.max(24, 196 - leftEnd);
    doc.setFont(fonts.sans, 'bold');
    let rightFontSize = 7.4;
    doc.setFontSize(rightFontSize);
    let rLines = doc.splitTextToSize(cleanRetailer, availRightW) as string[];
    if (rLines.length > 2) {
      rightFontSize = 6.6;
      doc.setFontSize(rightFontSize);
      rLines = doc.splitTextToSize(cleanRetailer, availRightW) as string[];
    }
    rLines = rLines.slice(0, 2);
    doc.setTextColor(242, 224, 184);
    if (rLines.length <= 1) {
      doc.text(rLines[0] ?? cleanRetailer, 196, 12.2, {align: 'right'});
    } else {
      doc.text(rLines[0], 196, 9.2, {align: 'right'});
      doc.text(rLines[1], 196, 13.4, {align: 'right'});
    }
  }

  doc.setFont(fonts.sans, 'normal');
  doc.setFontSize(7.4);
  doc.setTextColor(...CAMEL_RGB);
  doc.text(
    copy.headerSubtitle(
      blueprint.meta.season,
      marketLabel.toUpperCase(),
      blueprint.meta.storeCluster,
    ).slice(0, 102),
    14,
    21,
  );

  doc.setTextColor(215, 208, 196);
  doc.text(new Date().toLocaleDateString(copy.dateLocale), 196, 21, {
    align: 'right',
  });
  doc.setTextColor(...ESPRESSO_RGB);
}

function ensureSpace(
  doc: jsPDF,
  y: number,
  needed: number,
  fonts: PdfFontSet,
  copy: BpCopy,
  blueprint: PmBlueprintReport,
  marketLabel: string,
  retailerName?: string,
): number {
  if (y + needed > 282) {
    doc.addPage();
    drawBlueprintHeader(doc, fonts, copy, blueprint, marketLabel, retailerName);
    return 35;
  }
  return y;
}

function drawSectionHeading(
  doc: jsPDF,
  fonts: PdfFontSet,
  y: number,
  title: string,
): number {
  doc.setFont(fonts.serif, 'bold');
  doc.setFontSize(11.5);
  doc.setTextColor(...NAVY_RGB);
  doc.text(title, 14, y);
  doc.setDrawColor(...CAMEL_RGB);
  doc.setLineWidth(0.38);
  doc.line(14, y + 1.6, 196, y + 1.6);
  doc.setTextColor(...ESPRESSO_RGB);
  return y + 6.2;
}

function drawSubHeading(
  doc: jsPDF,
  fonts: PdfFontSet,
  y: number,
  title: string,
): number {
  doc.setFont(fonts.sans, 'bold');
  doc.setFontSize(9.2);
  doc.setTextColor(...NAVY_RGB);
  doc.text(title, 14, y);
  doc.setDrawColor(...BORDER_RGB);
  doc.setLineWidth(0.25);
  doc.line(14, y + 1.3, 196, y + 1.3);
  doc.setTextColor(...ESPRESSO_RGB);
  return y + 5.2;
}

function statusRgb(status: BlueprintStatus): [number, number, number] {
  if (status === 'ok') return MATCHED_GREEN_RGB;
  if (status === 'over') return MISSING_RED_RGB;
  if (status === 'under') return AMBER_RGB;
  return MUTED_RGB;
}

function drawPageOneReconciliationStrip(
  doc: jsPDF,
  fonts: PdfFontSet,
  copy: BpCopy,
  y: number,
  blueprint: PmBlueprintReport,
  reconciliation?: OrderReportReconciliation,
): number {
  const isIdentical = reconciliation ? reconciliation.exactMatchAll : true;
  const isScopeOk =
    Boolean(reconciliation) &&
    !isIdentical &&
    Boolean(reconciliation?.isMarketFiltered) &&
    Boolean(reconciliation?.exactMatchScopeVsReport);

  const bg: [number, number, number] = isIdentical
    ? [239, 249, 243]
    : isScopeOk
      ? [255, 249, 237]
      : [254, 242, 242];
  const border: [number, number, number] = isIdentical
    ? [134, 239, 172]
    : isScopeOk
      ? [252, 211, 77]
      : [252, 165, 165];
  const accent: [number, number, number] = isIdentical
    ? [21, 128, 61]
    : isScopeOk
      ? AMBER_RGB
      : MISSING_RED_RGB;

  doc.setFillColor(...bg);
  doc.setDrawColor(...border);
  doc.setLineWidth(0.3);
  doc.rect(14, y, 182, 8.2, 'FD');
  doc.setFillColor(...accent);
  doc.rect(14, y, 2, 8.2, 'F');

  const filesCnt = reconciliation?.attachedFilesCount ?? 1;
  const attU = fmtNumIt(reconciliation?.attachedUnits ?? blueprint.phase0.orderUnits, 0);
  const attV = fmtEurIt(reconciliation?.attachedValue ?? blueprint.phase0.orderCostTotal);
  const bpU = fmtNumIt(blueprint.phase0.orderUnits, 0);
  const bpV = fmtEurIt(blueprint.phase0.orderCostTotal);

  doc.setFont(fonts.sans, 'bold');
  doc.setFontSize(6.5);
  doc.setTextColor(...NAVY_RGB);
  doc.text(copy.reconStrip(filesCnt, attU, attV, bpU, bpV), 18, y + 5.2);

  const badge = isIdentical
    ? copy.reconBadgeOk
    : isScopeOk
      ? copy.reconBadgeScope
      : copy.reconBadgeDiff;
  doc.setTextColor(...accent);
  doc.text(badge, 194, y + 5.2, {align: 'right'});
  doc.setTextColor(...ESPRESSO_RGB);
  return y + 11.2;
}

function drawTopModelsTable(
  doc: jsPDF,
  fonts: PdfFontSet,
  copy: BpCopy,
  blueprint: PmBlueprintReport,
  marketLabel: string,
  retailerName: string | undefined,
  startY: number,
  contextTitle: string,
  models: BlueprintTopModelImpact[],
): number {
  if (models.length === 0) return startY;
  let y = ensureSpace(
    doc,
    startY,
    22,
    fonts,
    copy,
    blueprint,
    marketLabel,
    retailerName,
  );
  doc.setFont(fonts.sans, 'bold');
  doc.setFontSize(7.6);
  doc.setTextColor(...CAMEL_RGB);
  doc.text(copy.topModelsTitle(contextTitle), 14, y);
  y += 4.2;

  const cols = copy.topModelCols;
  doc.setFillColor(...NAVY_RGB);
  doc.rect(14, y - 3.2, 182, 4.8, 'F');
  doc.setFontSize(6.3);
  doc.setTextColor(251, 249, 245);
  doc.text(cols[0], 15.5, y);
  doc.text(cols[1], 36, y);
  doc.text(cols[2], 108, y);
  doc.text(cols[3], 136, y, {align: 'right'});
  doc.text(cols[4], 158, y, {align: 'right'});
  doc.text(cols[5], 178, y, {align: 'right'});
  doc.text(cols[6], 194.5, y, {align: 'right'});
  y += 4.4;

  doc.setFont(fonts.sans, 'normal');
  doc.setFontSize(6.4);
  const slice = models.slice(0, 10);
  let sumU = 0;
  let sumCost = 0;
  for (let i = 0; i < slice.length; i++) {
    const m = slice[i];
    sumU += m.units;
    sumCost += m.costEur;
    y = ensureSpace(doc, y, 4.5, fonts, copy, blueprint, marketLabel, retailerName);
    if (i % 2 === 1) {
      doc.setFillColor(...CREAM_BG_RGB);
      doc.rect(14, y - 3.0, 182, 4.1, 'F');
    }
    doc.setTextColor(...ESPRESSO_RGB);
    doc.text(m.styleNumber.slice(0, 11), 15.5, y);
    doc.text(`${m.styleName} · ${m.colorName}`.slice(0, 38), 36, y);
    doc.text(m.category.slice(0, 12), 108, y);
    doc.text(fmtNumIt(m.units, 0), 136, y, {align: 'right'});
    doc.text(fmtEurIt(m.costEur), 158, y, {align: 'right'});
    const stTxt =
      m.histStPct !== null || m.implicitStPct !== null
        ? `${fmtPctIt(m.histStPct)} / ${fmtPctIt(m.implicitStPct)}`
        : 'N/D';
    doc.text(stTxt, 178, y, {align: 'right'});
    doc.text(
      m.relativeIndex !== null ? fmtNumIt(m.relativeIndex, 2) : 'N/D',
      194.5,
      y,
      {align: 'right'},
    );
    y += 4.0;
  }

  y = ensureSpace(doc, y, 5.2, fonts, copy, blueprint, marketLabel, retailerName);
  doc.setFillColor(...TOTAL_ROW_RGB);
  doc.rect(14, y - 3.0, 182, 4.4, 'F');
  doc.setFont(fonts.sans, 'bold');
  doc.setTextColor(...NAVY_RGB);
  doc.text(`${copy.totalRow} Top ${slice.length}`, 15.5, y);
  doc.text(fmtNumIt(sumU, 0), 136, y, {align: 'right'});
  doc.text(fmtEurIt(sumCost), 158, y, {align: 'right'});
  doc.setTextColor(...ESPRESSO_RGB);
  return y + 5.4;
}

function drawBlueprintReconciliationAudit(
  doc: jsPDF,
  fonts: PdfFontSet,
  copy: BpCopy,
  blueprint: PmBlueprintReport,
  marketLabel: string,
  retailerName: string | undefined,
  reconciliation: OrderReportReconciliation,
  startY: number,
): number {
  let y = ensureSpace(
    doc,
    startY + 3,
    46,
    fonts,
    copy,
    blueprint,
    marketLabel,
    retailerName,
  );
  y = drawSubHeading(doc, fonts, y, copy.reconSectionTitle);

  const isIdentical = reconciliation.exactMatchAll;
  const isScopeOk =
    !isIdentical &&
    reconciliation.isMarketFiltered &&
    reconciliation.exactMatchScopeVsReport;

  const verdictBg: [number, number, number] = isIdentical
    ? [239, 249, 243]
    : isScopeOk
      ? [255, 249, 237]
      : [254, 242, 242];
  const verdictBorder: [number, number, number] = isIdentical
    ? [134, 239, 172]
    : isScopeOk
      ? [252, 211, 77]
      : [252, 165, 165];
  const verdictAccent: [number, number, number] = isIdentical
    ? MATCHED_GREEN_RGB
    : isScopeOk
      ? AMBER_RGB
      : MISSING_RED_RGB;

  const verdictText = isIdentical
    ? copy.reconVerdictOk
    : isScopeOk
      ? copy.reconVerdictScope(
          fmtNumIt(reconciliation.attachedUnits, 0),
          fmtEurIt(reconciliation.attachedValue),
          fmtNumIt(blueprint.phase0.orderUnits, 0),
          fmtEurIt(blueprint.phase0.orderCostTotal),
        )
      : copy.reconVerdictDiff(
          blueprint.phase0.orderUnits - reconciliation.attachedUnits,
          fmtEurIt(blueprint.phase0.orderCostTotal - reconciliation.attachedValue, true),
        );

  doc.setFont(fonts.sans, 'bold');
  doc.setFontSize(7.1);
  const verdictLines = doc.splitTextToSize(verdictText, 174) as string[];
  const boxH = Math.max(9, 4.5 + verdictLines.length * 3.6);
  y = ensureSpace(doc, y, boxH + 4, fonts, copy, blueprint, marketLabel, retailerName);
  doc.setFillColor(...verdictBg);
  doc.setDrawColor(...verdictBorder);
  doc.rect(14, y, 182, boxH, 'FD');
  doc.setFillColor(...verdictAccent);
  doc.rect(14, y, 2, boxH, 'F');
  doc.setTextColor(...verdictAccent);
  doc.text(verdictLines, 18, y + 4.5);
  y += boxH + 4.5;

  if (reconciliation.sourceFiles.length > 0) {
    y = ensureSpace(doc, y, 16, fonts, copy, blueprint, marketLabel, retailerName);
    doc.setFont(fonts.sans, 'bold');
    doc.setFontSize(6.5);
    doc.setTextColor(...CAMEL_RGB);
    const fCols = copy.reconFileCols;
    doc.text(fCols[0], 14, y);
    doc.text(fCols[1], 102, y, {align: 'right'});
    doc.text(fCols[2], 120, y, {align: 'right'});
    doc.text(fCols[3], 146, y, {align: 'right'});
    doc.text(fCols[4], 176, y, {align: 'right'});
    doc.text(fCols[5], 196, y, {align: 'right'});
    y += 4.2;

    doc.setFont(fonts.sans, 'normal');
    doc.setFontSize(6.7);
    for (const sf of reconciliation.sourceFiles) {
      y = ensureSpace(doc, y, 4.5, fonts, copy, blueprint, marketLabel, retailerName);
      doc.setTextColor(...ESPRESSO_RGB);
      doc.text(sf.fileName.slice(0, 44), 14, y);
      doc.text(String(sf.parsedRows), 102, y, {align: 'right'});
      doc.text(fmtNumIt(sf.units, 0), 120, y, {align: 'right'});
      doc.text(fmtEurIt(sf.value, true).replace(/^€\s*/, ''), 146, y, {align: 'right'});
      const declValFmt =
        sf.declaredValue !== null && sf.declaredValue !== undefined
          ? fmtEurIt(sf.declaredValue, true)
          : '';
      const declTxt =
        sf.declaredUnits !== null && sf.declaredUnits !== undefined
          ? `${fmtNumIt(sf.declaredUnits, 0)} ${copy.unitLbl}${declValFmt ? ` / ${declValFmt}` : ''}`
          : declValFmt || '-';
      doc.text(declTxt.slice(0, 26), 176, y, {align: 'right'});
      const chkOk = sf.declaredMatch !== false;
      doc.setFont(fonts.sans, 'bold');
      doc.setTextColor(...(chkOk ? MATCHED_GREEN_RGB : MISSING_RED_RGB));
      doc.text(
        sf.declaredMatch === false ? 'DIFF' : sf.declaredMatch === true ? 'OK' : 'SUM',
        196,
        y,
        {align: 'right'},
      );
      doc.setFont(fonts.sans, 'normal');
      y += 4.1;
    }

    y = ensureSpace(doc, y, 5.5, fonts, copy, blueprint, marketLabel, retailerName);
    doc.setFillColor(...TOTAL_ROW_RGB);
    doc.rect(14, y - 3.0, 182, 4.6, 'F');
    doc.setFont(fonts.sans, 'bold');
    doc.setFontSize(6.8);
    doc.setTextColor(...NAVY_RGB);
    doc.text(copy.reconFileTotalLabel(reconciliation.sourceFiles.length), 15.5, y);
    doc.text(
      String(reconciliation.sourceFiles.reduce((s, sf) => s + sf.parsedRows, 0)),
      102,
      y,
      {align: 'right'},
    );
    doc.text(fmtNumIt(reconciliation.attachedUnits, 0), 120, y, {align: 'right'});
    doc.text(fmtEurIt(reconciliation.attachedValue, true).replace(/^€\s*/, ''), 146, y, {
      align: 'right',
    });
    doc.text('100%', 195, y, {align: 'right'});
    y += 6.5;
  }

  y = ensureSpace(doc, y, 22, fonts, copy, blueprint, marketLabel, retailerName);
  const pCols = copy.reconParityCols;
  doc.setFont(fonts.sans, 'bold');
  doc.setFontSize(6.5);
  doc.setTextColor(...CAMEL_RGB);
  doc.text(pCols[0], 14, y);
  doc.text(pCols[1], 118, y, {align: 'right'});
  doc.text(pCols[2], 144, y, {align: 'right'});
  doc.text(pCols[3], 163, y, {align: 'right'});
  doc.text(pCols[4], 180, y, {align: 'right'});
  doc.text(pCols[5], 196, y, {align: 'right'});
  y += 4.3;

  const dU = blueprint.phase0.orderUnits - reconciliation.attachedUnits;
  const dV = blueprint.phase0.orderCostTotal - reconciliation.attachedValue;
  const bpOk = Math.abs(dU) < 0.001 && Math.abs(dV) < 0.01;
  const rows = [
    {
      label: copy.reconAttachedRow(reconciliation.attachedFilesCount),
      u: reconciliation.attachedUnits,
      v: reconciliation.attachedValue,
      dU: 0,
      dV: 0,
      ok: true,
    },
    {
      label: copy.reconBlueprintRow,
      u: blueprint.phase0.orderUnits,
      v: blueprint.phase0.orderCostTotal,
      dU,
      dV,
      ok: bpOk,
    },
  ];
  doc.setFontSize(6.8);
  for (const r of rows) {
    y = ensureSpace(doc, y, 4.6, fonts, copy, blueprint, marketLabel, retailerName);
    doc.setFont(fonts.sans, 'normal');
    doc.setTextColor(...ESPRESSO_RGB);
    doc.text(r.label, 14, y);
    doc.text(fmtNumIt(r.u, 0), 118, y, {align: 'right'});
    doc.text(fmtEurIt(r.v, true).replace(/^€\s*/, ''), 144, y, {align: 'right'});
    doc.text(`${r.dU > 0 ? '+' : ''}${fmtNumIt(r.dU, 0)}`, 163, y, {align: 'right'});
    doc.text(`${r.dV > 0 ? '+' : ''}${fmtNumIt(r.dV, 0)}`, 180, y, {align: 'right'});
    doc.setFont(fonts.sans, 'bold');
    doc.setTextColor(...(r.ok ? MATCHED_GREEN_RGB : MISSING_RED_RGB));
    doc.text(r.ok ? copy.reconIdentical : copy.reconDiff, 196, y, {align: 'right'});
    y += 4.4;
  }

  doc.setTextColor(...ESPRESSO_RGB);
  return y + 3;
}

export async function renderBlueprintPdfDocument(params: {
  doc: jsPDF;
  blueprint: PmBlueprintReport;
  marketLabel: string;
  retailerName?: string;
  reconciliation?: OrderReportReconciliation;
}): Promise<{fonts: PdfFontSet; addPage: () => number}> {
  const {doc, blueprint, marketLabel, retailerName, reconciliation} = params;
  const fonts = await ensurePdfUnicodeFonts(doc);
  const copy = BP_COPY[blueprint.lang];

  drawBlueprintHeader(doc, fonts, copy, blueprint, marketLabel, retailerName);
  let y = 31.5;

  // Reconciliation Integrity Strip
  y = drawPageOneReconciliationStrip(doc, fonts, copy, y, blueprint, reconciliation);

  // Blocking anomalies (>10% data) at the very top
  if (blueprint.blockingAnomalies.length > 0) {
    doc.setFont(fonts.sans, 'bold');
    doc.setFontSize(6.8);
    const allLines = blueprint.blockingAnomalies
      .slice(0, 5)
      .flatMap((a) => doc.splitTextToSize(`• ${a}`, 174) as string[]);
    const h = 9 + allLines.length * 3.4;
    y = ensureSpace(doc, y, h, fonts, copy, blueprint, marketLabel, retailerName);
    doc.setFillColor(254, 242, 242);
    doc.setDrawColor(248, 113, 113);
    doc.rect(14, y, 182, h, 'FD');
    doc.setFillColor(...MISSING_RED_RGB);
    doc.rect(14, y, 2, h, 'F');
    doc.setTextColor(...MISSING_RED_RGB);
    doc.text(copy.blockingTitle, 18, y + 4.5);
    doc.setFont(fonts.sans, 'normal');
    doc.setTextColor(...ESPRESSO_RGB);
    allLines.forEach((ln, idx) => {
      doc.text(ln, 18, y + 8.5 + idx * 3.4);
    });
    y += h + 4;
  } else {
    const h = 6.8;
    y = ensureSpace(doc, y, h, fonts, copy, blueprint, marketLabel, retailerName);
    doc.setFillColor(239, 249, 243);
    doc.setDrawColor(134, 239, 172);
    doc.rect(14, y, 182, h, 'FD');
    doc.setFillColor(...MATCHED_GREEN_RGB);
    doc.rect(14, y, 2, h, 'F');
    doc.setFont(fonts.sans, 'bold');
    doc.setFontSize(6.4);
    doc.setTextColor(...MATCHED_GREEN_RGB);
    doc.text(`${copy.blockingTitle}: `, 18, y + 4.4);
    const lblW = doc.getTextWidth(`${copy.blockingTitle}: `);
    doc.setFont(fonts.sans, 'normal');
    doc.setTextColor(...ESPRESSO_RGB);
    doc.text(copy.blockingNoneNote, 18 + lblW, y + 4.4);
    y += h + 3;
  }

  // Phase 0 Audit Strip
  y = ensureSpace(doc, y, 24, fonts, copy, blueprint, marketLabel, retailerName);
  y = drawSubHeading(doc, fonts, y, copy.phase0Title);
  doc.setFont(fonts.sans, 'bold');
  doc.setFontSize(6.8);
  const p0Badge = blueprint.phase0.isPartial
    ? copy.phase0PartialBadge
    : copy.phase0CompleteBadge;
  doc.setTextColor(...(blueprint.phase0.isPartial ? AMBER_RGB : MATCHED_GREEN_RGB));
  doc.text(p0Badge, 196, y - 6.3, {align: 'right'});

  doc.setFont(fonts.sans, 'normal');
  doc.setFontSize(6.9);
  doc.setTextColor(...ESPRESSO_RGB);
  const unitLbl =
    blueprint.lang === 'ru' ? 'шт.' : blueprint.lang === 'en' ? 'pcs' : 'pz';
  const rowsLbl =
    blueprint.lang === 'ru' ? 'строк' : blueprint.lang === 'en' ? 'rows' : 'righe';
  const p0Lines =
    blueprint.lang === 'ru'
      ? [
          `Заказ: ${blueprint.phase0.orderRows} ${rowsLbl} · ${fmtNumIt(blueprint.phase0.orderUnits, 0)} ${unitLbl} · ${fmtEurIt(blueprint.phase0.orderCostTotal, true)} (${blueprint.meta.valueBaseLabel}) · Retail: ${fmtEurIt(blueprint.phase0.orderRetailTotal)}`,
          `Sell-Out PP: ${blueprint.phase0.sellOutPresent ? `${blueprint.phase0.sellOutRows} ${rowsLbl} · ${fmtNumIt(blueprint.phase0.sellOutPurchased, 0)} закуп. / ${fmtNumIt(blueprint.phase0.sellOutSoldFullPrice, 0)} прод. (база: ${blueprint.phase0.sellOutBaseUsed})` : 'НЕТ'}  |  ST% > 100% искл.: ${blueprint.phase0.stOver100Count} (${fmtNumIt(blueprint.phase0.stOver100Units, 0)} ${unitLbl})`,
          ...(blueprint.phase0.otherAnomalies.slice(0, 2)),
        ]
      : blueprint.lang === 'en'
        ? [
            `Order: ${blueprint.phase0.orderRows} ${rowsLbl} · ${fmtNumIt(blueprint.phase0.orderUnits, 0)} ${unitLbl} · ${fmtEurIt(blueprint.phase0.orderCostTotal, true)} (${blueprint.meta.valueBaseLabel}) · Retail: ${fmtEurIt(blueprint.phase0.orderRetailTotal)}`,
            `Sell-Out FP: ${blueprint.phase0.sellOutPresent ? `${blueprint.phase0.sellOutRows} ${rowsLbl} · ${fmtNumIt(blueprint.phase0.sellOutPurchased, 0)} purch. / ${fmtNumIt(blueprint.phase0.sellOutSoldFullPrice, 0)} sold (base: ${blueprint.phase0.sellOutBaseUsed})` : 'ABSENT'}  |  ST% > 100% excl.: ${blueprint.phase0.stOver100Count} (${fmtNumIt(blueprint.phase0.stOver100Units, 0)} ${unitLbl})`,
            ...(blueprint.phase0.otherAnomalies.slice(0, 2)),
          ]
        : [
            `Ordine: ${blueprint.phase0.orderRows} ${rowsLbl} · ${fmtNumIt(blueprint.phase0.orderUnits, 0)} ${unitLbl} · ${fmtEurIt(blueprint.phase0.orderCostTotal, true)} (${blueprint.meta.valueBaseLabel}) · Retail: ${fmtEurIt(blueprint.phase0.orderRetailTotal)}`,
            `Sell-Out PP: ${blueprint.phase0.sellOutPresent ? `${blueprint.phase0.sellOutRows} ${rowsLbl} · ${fmtNumIt(blueprint.phase0.sellOutPurchased, 0)} acq. / ${fmtNumIt(blueprint.phase0.sellOutSoldFullPrice, 0)} vend. (base: ${blueprint.phase0.sellOutBaseUsed})` : 'ASSENTE'}  |  ST% > 100% escl.: ${blueprint.phase0.stOver100Count} (${fmtNumIt(blueprint.phase0.stOver100Units, 0)} ${unitLbl})`,
            ...(blueprint.phase0.otherAnomalies.slice(0, 2)),
          ];
  for (const ln of p0Lines) {
    const wrapped = doc.splitTextToSize(ln, 180) as string[];
    y = ensureSpace(doc, y, wrapped.length * 3.6 + 1, fonts, copy, blueprint, marketLabel, retailerName);
    doc.text(wrapped, 14, y);
    y += wrapped.length * 3.6 + 0.6;
  }
  y += 2.5;

  // =========================================================================
  // 1. VERDETTO DEL PRODUCT MANAGER
  // =========================================================================
  y = ensureSpace(doc, y, 48, fonts, copy, blueprint, marketLabel, retailerName);
  y = drawSectionHeading(doc, fonts, y, copy.s1Title);

  const riskColor =
    blueprint.verdict.overallRisk === 'high'
      ? MISSING_RED_RGB
      : blueprint.verdict.overallRisk === 'medium'
        ? AMBER_RGB
        : MATCHED_GREEN_RGB;
  doc.setFillColor(...CREAM_BG_RGB);
  doc.setDrawColor(...riskColor);
  doc.setLineWidth(0.35);

  doc.setFont(fonts.sans, 'normal');
  doc.setFontSize(7.1);
  const vBullets = blueprint.verdict.lines
    .slice(0, 5)
    .flatMap((line) => doc.splitTextToSize(`• ${line}`, 175) as string[]);
  const verdictBoxH = 11 + vBullets.length * 3.6;
  y = ensureSpace(doc, y, verdictBoxH + 22, fonts, copy, blueprint, marketLabel, retailerName);

  doc.rect(14, y, 182, verdictBoxH, 'FD');
  doc.setFillColor(...riskColor);
  doc.rect(14, y, 2.2, verdictBoxH, 'F');

  doc.setFont(fonts.sans, 'bold');
  doc.setFontSize(7.8);
  doc.setTextColor(...riskColor);
  doc.text(copy.riskLabels[blueprint.verdict.overallRisk], 18.5, y + 5.2);

  doc.setFontSize(7.2);
  doc.setTextColor(...NAVY_RGB);
  doc.text(copy.issueLabels[blueprint.verdict.issueType], 64, y + 5.2);

  doc.setFont(fonts.sans, 'normal');
  doc.setFontSize(6.6);
  doc.setTextColor(...MUTED_RGB);
  doc.text(
    `${copy.overBuyExp} ${fmtPctIt(blueprint.verdict.overBuyHighMedCostPct)}`,
    193.5,
    y + 5.2,
    {align: 'right'},
  );

  doc.setFontSize(7.0);
  doc.setTextColor(...ESPRESSO_RGB);
  vBullets.forEach((ln, idx) => {
    doc.text(ln, 18.5, y + 9.5 + idx * 3.6);
  });
  y += verdictBoxH + 4;

  // 4 Summary KPI cards
  const kpiW = 43.5;
  const kpiGap = 2.66;
  const orphanLbl =
    blueprint.lang === 'ru' ? 'сирот' : blueprint.lang === 'en' ? 'orphans' : 'orfani';
  const targetLbl = blueprint.lang === 'ru' ? 'Цель' : 'Target';
  const kpiCards = [
    {
      title: copy.kpiOtbBudget,
      val: fmtEurIt(blueprint.meta.budgetOtbCost),
      sub: `${fmtNumIt(blueprint.phase0.orderUnits, 0)} ${unitLbl} (±2% OTB)`,
    },
    {
      title: copy.kpiRetailTotal,
      val: fmtEurIt(blueprint.phase0.orderRetailTotal),
      sub:
        blueprint.pillar5PriceArch.orderAvgRetail !== null
          ? `Avg ${fmtEurIt(blueprint.pillar5PriceArch.orderAvgRetail)}`
          : copy.p5NotCalcTitle,
    },
    {
      title: copy.kpiTopBottom,
      val: fmtRatioIt(blueprint.pillar2TopBottom.orderUnitsRatioVarA),
      sub: `${targetLbl} ${fmtRatioIt(blueprint.pillar2TopBottom.targetRatio)}`,
    },
    {
      title: copy.kpiColorMix,
      val: `${fmtNumIt(blueprint.pillar4Colors.continuativiPct, 0)}% / ${fmtNumIt(blueprint.pillar4Colors.modaPct, 0)}%`,
      sub: `${blueprint.pillar4Colors.orphans.length} ${orphanLbl}`,
    },
  ];
  kpiCards.forEach((c, idx) => {
    const cx = 14 + idx * (kpiW + kpiGap);
    doc.setFillColor(...CREAM_BG_RGB);
    doc.setDrawColor(...BORDER_RGB);
    doc.setLineWidth(0.25);
    doc.rect(cx, y, kpiW, 17, 'FD');
    doc.setFont(fonts.sans, 'bold');
    doc.setFontSize(6.1);
    doc.setTextColor(...MUTED_RGB);
    doc.text(c.title, cx + 2.5, y + 4.4);
    doc.setFont(fonts.serif, 'bold');
    doc.setFontSize(10.5);
    doc.setTextColor(...NAVY_RGB);
    doc.text(c.val.slice(0, 18), cx + 2.5, y + 10.6);
    doc.setFont(fonts.sans, 'normal');
    doc.setFontSize(6.0);
    doc.setTextColor(...CAMEL_RGB);
    doc.text(c.sub.slice(0, 26), cx + 2.5, y + 14.8);
  });
  doc.setTextColor(...ESPRESSO_RGB);
  y += 22;

  // =========================================================================
  // 2. CRUSCOTTO COMPARATIVO
  // =========================================================================
  y = ensureSpace(doc, y, 36, fonts, copy, blueprint, marketLabel, retailerName);
  y = drawSectionHeading(doc, fonts, y, copy.s2Title);

  const drawCruscottoHeader = () => {
    const cc = copy.cruscottoCols;
    doc.setFillColor(...NAVY_RGB);
    doc.rect(14, y - 3.2, 182, 5.0, 'F');
    doc.setFont(fonts.sans, 'bold');
    doc.setFontSize(6.4);
    doc.setTextColor(251, 249, 245);
    doc.text(cc[0], 15.5, y);
    doc.text(cc[1], 88, y, {align: 'right'});
    doc.text(cc[2], 112, y, {align: 'right'});
    doc.text(cc[3], 134, y, {align: 'right'});
    doc.text(cc[4], 156, y, {align: 'right'});
    doc.text(cc[5], 174, y, {align: 'right'});
    doc.text(cc[6], 194.5, y, {align: 'right'});
    y += 4.6;
  };
  drawCruscottoHeader();

  let currentSec: string | null = null;
  for (let idx = 0; idx < blueprint.cruscotto.length; idx++) {
    const row = blueprint.cruscotto[idx];
    if (row.section !== currentSec) {
      currentSec = row.section;
      y = ensureSpace(doc, y, 9, fonts, copy, blueprint, marketLabel, retailerName);
      doc.setFillColor(...TOTAL_ROW_RGB);
      doc.rect(14, y - 3.0, 182, 4.3, 'F');
      doc.setFont(fonts.sans, 'bold');
      doc.setFontSize(6.3);
      doc.setTextColor(...NAVY_RGB);
      doc.text(copy.sectionLabels[row.section], 15.5, y);
      y += 4.3;
    }
    y = ensureSpace(doc, y, 4.5, fonts, copy, blueprint, marketLabel, retailerName);
    if (idx % 2 === 1) {
      doc.setFillColor(...CREAM_BG_RGB);
      doc.rect(14, y - 3.0, 182, 4.1, 'F');
    }
    doc.setFont(fonts.sans, 'normal');
    doc.setFontSize(6.6);
    doc.setTextColor(...ESPRESSO_RGB);
    doc.text(row.label.slice(0, 36), 15.5, y);
    doc.text(row.histPct, 88, y, {align: 'right'});
    doc.text(row.orderPct, 112, y, {align: 'right'});
    doc.text(row.deltaStr, 134, y, {align: 'right'});
    doc.text(row.implicitStStr, 156, y, {align: 'right'});
    doc.setFont(fonts.sans, 'bold');
    doc.setTextColor(...statusRgb(row.status));
    doc.text(copy.statusLabels[row.status], 174, y, {align: 'right'});
    doc.setFont(fonts.sans, 'normal');
    doc.setTextColor(...MUTED_RGB);
    doc.text(copy.confLabels[row.confidence], 194.5, y, {align: 'right'});
    y += 4.2;
  }
  y += 4;

  // =========================================================================
  // 3. PIANO D'AZIONE & SIMULAZIONE PRIMA / DOPO
  // =========================================================================
  y = ensureSpace(doc, y, 42, fonts, copy, blueprint, marketLabel, retailerName);
  y = drawSectionHeading(doc, fonts, y, copy.s3Title);

  if (blueprint.actions.length === 0) {
    doc.setFont(fonts.sans, 'normal');
    doc.setFontSize(7.4);
    doc.setTextColor(...MATCHED_GREEN_RGB);
    doc.text(copy.noActionsMsg, 14, y);
    y += 6;
  } else {
    const ac = copy.actionCols;
    doc.setFillColor(...NAVY_RGB);
    doc.rect(14, y - 3.2, 182, 5.0, 'F');
    doc.setFont(fonts.sans, 'bold');
    doc.setFontSize(6.2);
    doc.setTextColor(251, 249, 245);
    doc.text(ac[0], 15.5, y);
    doc.text(ac[1], 21, y);
    doc.text(ac[2], 116, y, {align: 'right'});
    doc.text(ac[3], 136, y, {align: 'right'});
    doc.text(ac[4], 156, y, {align: 'right'});
    doc.text(ac[5], 159, y);
    doc.text(ac[6], 194.5, y, {align: 'right'});
    y += 4.8;

    let netDU = 0;
    let netDCost = 0;
    let netDRetail = 0;
    let hasNetRetail = false;
    for (const act of blueprint.actions) {
      netDU += act.deltaUnits;
      netDCost += act.deltaCostEur;
      if (act.deltaRetailEur !== null) {
        netDRetail += act.deltaRetailEur;
        hasNetRetail = true;
      }
      doc.setFont(fonts.sans, 'normal');
      doc.setFontSize(6.3);
      const actLines = doc.splitTextToSize(
        `${act.verbLabel}: ${act.actionText} (${act.supportingData})`,
        80,
      ) as string[];
      const riskLines = doc.splitTextToSize(act.riskIfSkipped, 28) as string[];
      const maxL = Math.max(actLines.length, riskLines.length, 1);
      const rowH = maxL * 3.3 + 2.0;
      y = ensureSpace(doc, y, rowH + 2, fonts, copy, blueprint, marketLabel, retailerName);

      doc.setFont(fonts.sans, 'bold');
      doc.setTextColor(...NAVY_RGB);
      doc.text(String(act.priority), 15.5, y);
      doc.setFont(fonts.sans, 'normal');
      doc.setTextColor(...ESPRESSO_RGB);
      doc.text(actLines, 21, y);
      doc.text(`${act.deltaUnits >= 0 ? '+' : ''}${fmtNumIt(act.deltaUnits, 0)}`, 116, y, {
        align: 'right',
      });
      doc.text(
        `${act.deltaCostEur >= 0 ? '+' : ''}${fmtEurIt(act.deltaCostEur)}`,
        136,
        y,
        {align: 'right'},
      );
      doc.text(
        act.deltaRetailEur !== null
          ? `${act.deltaRetailEur >= 0 ? '+' : ''}${fmtEurIt(act.deltaRetailEur)}`
          : 'N/D',
        156,
        y,
        {align: 'right'},
      );
      doc.setFontSize(6.0);
      doc.setTextColor(...MUTED_RGB);
      doc.text(riskLines, 159, y);
      doc.setTextColor(...NAVY_RGB);
      doc.text(copy.confLabels[act.confidence], 194.5, y, {align: 'right'});

      doc.setDrawColor(...BORDER_RGB);
      doc.setLineWidth(0.18);
      doc.line(14, y + rowH - 1.8, 196, y + rowH - 1.8);
      y += rowH + 1.0;
    }

    y = ensureSpace(doc, y, 5.5, fonts, copy, blueprint, marketLabel, retailerName);
    doc.setFillColor(...TOTAL_ROW_RGB);
    doc.rect(14, y - 3.0, 182, 4.6, 'F');
    doc.setFont(fonts.sans, 'bold');
    doc.setFontSize(6.6);
    doc.setTextColor(...NAVY_RGB);
    doc.text(copy.actionsTotalLabel(blueprint.actions.length), 21, y);
    doc.text(`${netDU >= 0 ? '+' : ''}${fmtNumIt(netDU, 0)}`, 116, y, {align: 'right'});
    doc.text(`${netDCost >= 0 ? '+' : ''}${fmtEurIt(netDCost)}`, 136, y, {align: 'right'});
    doc.text(
      hasNetRetail ? `${netDRetail >= 0 ? '+' : ''}${fmtEurIt(netDRetail)}` : 'N/D',
      156,
      y,
      {align: 'right'},
    );
    y += 6.2;
  }

  // PRIMA / DOPO Simulation Table
  y = ensureSpace(doc, y, 36, fonts, copy, blueprint, marketLabel, retailerName);
  y = drawSubHeading(doc, fonts, y, copy.simTitle);
  const simC = copy.simCols;
  doc.setFillColor(...NAVY_RGB);
  doc.rect(14, y - 3.2, 182, 4.8, 'F');
  doc.setFont(fonts.sans, 'bold');
  doc.setFontSize(6.3);
  doc.setTextColor(251, 249, 245);
  doc.text(simC[0], 15.5, y);
  doc.text(simC[1], 116, y, {align: 'right'});
  doc.text(simC[2], 156, y, {align: 'right'});
  doc.text(simC[3], 194.5, y, {align: 'right'});
  y += 4.5;

  const {before: bSnap, after: aSnap} = blueprint.simulation;
  const simTableRows: Array<[string, string, string, string]> = [
    [
      copy.simRows.units,
      fmtNumIt(bSnap.units, 0),
      fmtNumIt(aSnap.units, 0),
      `${aSnap.units - bSnap.units >= 0 ? '+' : ''}${fmtNumIt(aSnap.units - bSnap.units, 0)}`,
    ],
    [
      copy.simRows.cost,
      fmtEurIt(bSnap.costEur),
      fmtEurIt(aSnap.costEur),
      `${blueprint.simulation.budgetDeltaEur >= 0 ? '+' : ''}${fmtEurIt(blueprint.simulation.budgetDeltaEur)} (${fmtNumIt(blueprint.simulation.budgetDeltaPct, 2)}%)`,
    ],
    [
      copy.simRows.retail,
      fmtEurIt(bSnap.retailEur),
      fmtEurIt(aSnap.retailEur),
      bSnap.retailEur !== null && aSnap.retailEur !== null
        ? `${aSnap.retailEur - bSnap.retailEur >= 0 ? '+' : ''}${fmtEurIt(aSnap.retailEur - bSnap.retailEur)}`
        : 'N/D',
    ],
    [
      copy.simRows.tbUnits,
      fmtRatioIt(bSnap.topsBottomsUnitsRatio),
      fmtRatioIt(aSnap.topsBottomsUnitsRatio),
      bSnap.topsBottomsUnitsRatio !== null && aSnap.topsBottomsUnitsRatio !== null
        ? `${aSnap.topsBottomsUnitsRatio - bSnap.topsBottomsUnitsRatio >= 0 ? '+' : ''}${fmtNumIt(aSnap.topsBottomsUnitsRatio - bSnap.topsBottomsUnitsRatio, 2)}`
        : 'N/D',
    ],
    [
      copy.simRows.tbValue,
      fmtRatioIt(bSnap.topsBottomsValueRatio),
      fmtRatioIt(aSnap.topsBottomsValueRatio),
      bSnap.topsBottomsValueRatio !== null && aSnap.topsBottomsValueRatio !== null
        ? `${aSnap.topsBottomsValueRatio - bSnap.topsBottomsValueRatio >= 0 ? '+' : ''}${fmtNumIt(aSnap.topsBottomsValueRatio - bSnap.topsBottomsValueRatio, 2)}`
        : 'N/D',
    ],
    [
      copy.simRows.topTier,
      fmtPctIt(bSnap.topTierSharePct),
      fmtPctIt(aSnap.topTierSharePct),
      bSnap.topTierSharePct !== null && aSnap.topTierSharePct !== null
        ? `${aSnap.topTierSharePct - bSnap.topTierSharePct >= 0 ? '+' : ''}${fmtNumIt(aSnap.topTierSharePct - bSnap.topTierSharePct, 1)} pp`
        : 'N/D',
    ],
  ];
  doc.setFont(fonts.sans, 'normal');
  doc.setFontSize(6.5);
  simTableRows.forEach((sr, idx) => {
    y = ensureSpace(doc, y, 4.4, fonts, copy, blueprint, marketLabel, retailerName);
    if (idx % 2 === 1) {
      doc.setFillColor(...CREAM_BG_RGB);
      doc.rect(14, y - 3.0, 182, 4.1, 'F');
    }
    doc.setTextColor(...ESPRESSO_RGB);
    doc.text(sr[0], 15.5, y);
    doc.text(sr[1], 116, y, {align: 'right'});
    doc.text(sr[2], 156, y, {align: 'right'});
    doc.text(sr[3], 194.5, y, {align: 'right'});
    y += 4.2;
  });
  doc.setFont(fonts.sans, 'bold');
  doc.setFontSize(6.6);
  doc.setTextColor(
    ...(blueprint.simulation.withinBudgetConstraint ? MATCHED_GREEN_RGB : AMBER_RGB),
  );
  doc.text(blueprint.simulation.recheckNote, 14, y + 1.2);
  doc.setTextColor(...ESPRESSO_RGB);
  y += 7;

  // =========================================================================
  // 4. ANALISI PER PILASTRO
  // =========================================================================
  y = ensureSpace(doc, y, 32, fonts, copy, blueprint, marketLabel, retailerName);
  y = drawSectionHeading(doc, fonts, y, copy.s4Title);

  // --- 4.1 Categorie ---
  y = drawSubHeading(doc, fonts, y, copy.p1Title);
  const p1c = copy.p1Cols;
  doc.setFillColor(...NAVY_RGB);
  doc.rect(14, y - 3.2, 182, 4.8, 'F');
  doc.setFont(fonts.sans, 'bold');
  doc.setFontSize(6.2);
  doc.setTextColor(251, 249, 245);
  doc.text(p1c[0], 15.5, y);
  doc.text(p1c[1], 72, y, {align: 'right'});
  doc.text(p1c[2], 90, y, {align: 'right'});
  doc.text(p1c[3], 108, y, {align: 'right'});
  doc.text(p1c[4], 126, y, {align: 'right'});
  doc.text(p1c[5], 142, y, {align: 'right'});
  doc.text(p1c[6], 164, y, {align: 'right'});
  doc.text(p1c[7], 181, y, {align: 'right'});
  doc.text(p1c[8], 194.5, y, {align: 'right'});
  y += 4.5;

  doc.setFontSize(6.4);
  blueprint.pillar1Categories.rows.forEach((cr, idx) => {
    y = ensureSpace(doc, y, 4.4, fonts, copy, blueprint, marketLabel, retailerName);
    if (idx % 2 === 1) {
      doc.setFillColor(...CREAM_BG_RGB);
      doc.rect(14, y - 3.0, 182, 4.1, 'F');
    }
    doc.setFont(fonts.sans, 'normal');
    doc.setTextColor(...ESPRESSO_RGB);
    doc.text(cr.category, 15.5, y);
    doc.text(fmtNumIt(cr.histPurchased, 0), 72, y, {align: 'right'});
    doc.text(fmtNumIt(cr.histSold, 0), 90, y, {align: 'right'});
    doc.text(fmtPctIt(cr.histStPct), 108, y, {align: 'right'});
    doc.text(fmtNumIt(cr.orderUnits, 0), 126, y, {align: 'right'});
    doc.text(fmtPctIt(cr.orderSharePct), 142, y, {align: 'right'});
    doc.text(fmtEurIt(cr.orderCost), 164, y, {align: 'right'});
    doc.text(fmtPctIt(cr.implicitStPct), 181, y, {align: 'right'});
    doc.setFont(fonts.sans, 'bold');
    doc.setTextColor(...statusRgb(cr.status));
    doc.text(copy.statusLabels[cr.status], 194.5, y, {align: 'right'});
    y += 4.2;
  });

  // Pillar 1 Total row
  y = ensureSpace(doc, y, 5.5, fonts, copy, blueprint, marketLabel, retailerName);
  doc.setFillColor(...TOTAL_ROW_RGB);
  doc.rect(14, y - 3.0, 182, 4.6, 'F');
  doc.setFont(fonts.sans, 'bold');
  doc.setFontSize(6.5);
  doc.setTextColor(...NAVY_RGB);
  doc.text(copy.totalRow, 15.5, y);
  doc.text(fmtNumIt(blueprint.pillar1Categories.totalHistPurchased, 0), 72, y, {align: 'right'});
  doc.text(fmtNumIt(blueprint.pillar1Categories.totalHistSold, 0), 90, y, {align: 'right'});
  doc.text(fmtPctIt(blueprint.pillar1Categories.totalHistStPct), 108, y, {align: 'right'});
  doc.text(fmtNumIt(blueprint.pillar1Categories.totalOrderUnits, 0), 126, y, {align: 'right'});
  doc.text('100,0%', 142, y, {align: 'right'});
  doc.text(fmtEurIt(blueprint.pillar1Categories.totalOrderCost, true), 164, y, {align: 'right'});
  doc.text(fmtPctIt(blueprint.pillar1Categories.totalImplicitStPct), 181, y, {align: 'right'});
  doc.text('100%', 194.5, y, {align: 'right'});
  y += 5.5;

  if (blueprint.pillar1Categories.ceremonyRiskNote) {
    const cLines = doc.splitTextToSize(
      `${copy.p1CeremonyAlert} ${blueprint.pillar1Categories.ceremonyRiskNote}`,
      178,
    ) as string[];
    y = ensureSpace(doc, y, cLines.length * 3.6 + 3, fonts, copy, blueprint, marketLabel, retailerName);
    doc.setFont(fonts.sans, 'bold');
    doc.setFontSize(6.6);
    doc.setTextColor(...AMBER_RGB);
    doc.text(cLines, 14, y);
    y += cLines.length * 3.6 + 2.5;
  }

  y = drawTopModelsTable(
    doc,
    fonts,
    copy,
    blueprint,
    marketLabel,
    retailerName,
    y,
    '4.1',
    blueprint.pillar1Categories.topModels,
  );

  // --- 4.2 Tops : Bottoms ---
  y = ensureSpace(doc, y, 36, fonts, copy, blueprint, marketLabel, retailerName);
  y = drawSubHeading(doc, fonts, y, copy.p2Title);
  const p2 = blueprint.pillar2TopBottom;
  const p2Rows: Array<[string, string]> = [
    [copy.p2Metrics.benchmark, `${fmtRatioIt(p2.benchmarkRatio)} (62,5% TOP / 37,5% BOTTOM · tol. ±0,15)`],
    [copy.p2Metrics.histUnits, `${fmtRatioIt(p2.histUnitsRatio)} (${copy.confLabels[p2.histConfidence]})`],
    [copy.p2Metrics.histValue, fmtRatioIt(p2.histValueRatio)],
    [copy.p2Metrics.targetWeighted, fmtRatioIt(p2.targetRatio)],
    [copy.p2Metrics.ordVarA, `${fmtRatioIt(p2.orderUnitsRatioVarA)} (${p2.topsUnits} TOP / ${p2.bottomsUnits} BOTTOM)`],
    [copy.p2Metrics.ordVarB, `${fmtRatioIt(p2.orderUnitsRatioVarB)} (Twin-set: ${p2.twinSetUnits} ${copy.unitLbl})`],
    [copy.p2Metrics.ordValue, `${fmtRatioIt(p2.orderValueRatio)}${p2.valueStatusNote ? ` · ${p2.valueStatusNote}` : ''}`],
    [copy.p2Metrics.outerwearSep, `${fmtNumIt(p2.outerwearUnits, 0)} ${copy.unitLbl} · ${fmtEurIt(p2.outerwearCost)}`],
  ];
  doc.setFillColor(...NAVY_RGB);
  doc.rect(14, y - 3.2, 182, 4.8, 'F');
  doc.setFont(fonts.sans, 'bold');
  doc.setFontSize(6.3);
  doc.setTextColor(251, 249, 245);
  doc.text(copy.p2Cols[0], 15.5, y);
  doc.text(copy.p2Cols[1], 88, y);
  y += 4.5;

  p2Rows.forEach(([lbl, val], idx) => {
    const valLines = doc.splitTextToSize(val, 105) as string[];
    const rh = Math.max(4.2, valLines.length * 3.5 + 1.0);
    y = ensureSpace(doc, y, rh, fonts, copy, blueprint, marketLabel, retailerName);
    if (idx % 2 === 1) {
      doc.setFillColor(...CREAM_BG_RGB);
      doc.rect(14, y - 3.0, 182, rh, 'F');
    }
    doc.setFont(fonts.sans, 'bold');
    doc.setFontSize(6.4);
    doc.setTextColor(...NAVY_RGB);
    doc.text(lbl.slice(0, 44), 15.5, y);
    doc.setFont(fonts.sans, 'normal');
    doc.setTextColor(...ESPRESSO_RGB);
    doc.text(valLines, 88, y);
    y += rh;
  });

  doc.setFont(fonts.sans, 'bold');
  doc.setFontSize(6.6);
  doc.setTextColor(...CAMEL_RGB);
  const rebLines = doc.splitTextToSize(p2.rebalanceSuggestion, 180) as string[];
  y = ensureSpace(doc, y, rebLines.length * 3.5 + 3, fonts, copy, blueprint, marketLabel, retailerName);
  doc.text(rebLines, 14, y + 1);
  y += rebLines.length * 3.5 + 3;

  y = drawTopModelsTable(
    doc,
    fonts,
    copy,
    blueprint,
    marketLabel,
    retailerName,
    y,
    '4.2',
    p2.topModels,
  );

  // --- 4.3 Curva Taglie per Categoria ---
  y = ensureSpace(doc, y, 26, fonts, copy, blueprint, marketLabel, retailerName);
  y = drawSubHeading(doc, fonts, y, copy.p3Title);

  for (const sec of blueprint.pillar3SizeCurve.sections) {
    y = ensureSpace(doc, y, 25, fonts, copy, blueprint, marketLabel, retailerName);
    const totalCatSt =
      sec.histStTotalPct !== undefined
        ? sec.histStTotalPct
        : sec.histPurchasedTotal > 0
          ? (sec.histSoldTotal / sec.histPurchasedTotal) * 100
          : null;

    doc.setFont(fonts.sans, 'bold');
    doc.setFontSize(7.6);
    doc.setTextColor(...NAVY_RGB);
    doc.text(
      `${sec.sectionTitle} — ${fmtNumIt(sec.orderUnits, 0)} ${copy.unitLbl} · ${fmtEurIt(sec.orderCost)}`,
      14,
      y,
    );
    doc.setFont(fonts.sans, 'normal');
    doc.setFontSize(6.3);
    doc.setTextColor(...MUTED_RGB);
    doc.text(
      copy.p3FitSummary(sec.fitSummary.regular, sec.fitSummary.oversize, sec.fitSummary.slim),
      196,
      y,
      {align: 'right'},
    );
    y += 3.6;

    if (sec.histPurchasedTotal > 0 || sec.histSoldTotal > 0) {
      doc.setFont(fonts.sans, 'bold');
      doc.setFontSize(6.4);
      doc.setTextColor(...CAMEL_RGB);
      const catHistSummary =
        blueprint.lang === 'en'
          ? `Category Hist. FP: ${fmtNumIt(sec.histPurchasedTotal, 0)} purch. · ${fmtNumIt(sec.histSoldTotal, 0)} sold · ST% PP: ${fmtPctIt(totalCatSt)}`
          : blueprint.lang === 'ru'
            ? `История категории PP: ${fmtNumIt(sec.histPurchasedTotal, 0)} закуп. · ${fmtNumIt(sec.histSoldTotal, 0)} прод. · ST% PP: ${fmtPctIt(totalCatSt)}`
            : `Storico PP categoria: ${fmtNumIt(sec.histPurchasedTotal, 0)} acq. · ${fmtNumIt(sec.histSoldTotal, 0)} vend. · ST% PP: ${fmtPctIt(totalCatSt)}`;
      doc.text(catHistSummary, 14, y);
      y += 3.8;
    } else {
      y += 0.6;
    }

    const sc = copy.p3SizeCols;
    doc.setFillColor(...NAVY_RGB);
    doc.rect(14, y - 3.0, 182, 4.6, 'F');
    doc.setFont(fonts.sans, 'bold');
    doc.setFontSize(6.1);
    doc.setTextColor(251, 249, 245);
    doc.text(sc[0], 15.5, y);
    doc.text(sc[1], 66, y, {align: 'right'});
    doc.text(sc[2], 83, y, {align: 'right'});
    doc.text(sc[3], 100, y, {align: 'right'});
    doc.text(sc[4], 119, y, {align: 'right'});
    doc.text(sc[5], 137, y, {align: 'right'});
    doc.text(sc[6], 156, y, {align: 'right'});
    doc.text(sc[7], 176, y, {align: 'right'});
    doc.text(sc[8], 194.5, y, {align: 'right'});
    y += 4.3;

    doc.setFontSize(6.3);
    sec.rows.forEach((sr, idx) => {
      y = ensureSpace(doc, y, 4.2, fonts, copy, blueprint, marketLabel, retailerName);
      if (idx % 2 === 1) {
        doc.setFillColor(...CREAM_BG_RGB);
        doc.rect(14, y - 2.8, 182, 3.9, 'F');
      }
      doc.setFont(fonts.sans, sr.isStockout ? 'bold' : 'normal');
      doc.setTextColor(...(sr.isStockout ? MISSING_RED_RGB : ESPRESSO_RGB));
      doc.text(`${sr.size}${sr.isStockout ? ' *' : ''}`, 15.5, y);
      doc.setFont(fonts.sans, 'normal');
      doc.setTextColor(...ESPRESSO_RGB);
      doc.text(
        sr.histPurchasedKnown === false ? 'N/D' : fmtNumIt(sr.histPurchased, 0),
        66,
        y,
        {align: 'right'},
      );
      doc.text(fmtNumIt(sr.histSold, 0), 83, y, {align: 'right'});
      doc.text(fmtPctIt(sr.histStPct), 100, y, {align: 'right'});
      doc.text(
        sr.targetCurvePct !== null ? fmtPctIt(sr.targetCurvePct) : '—',
        119,
        y,
        {align: 'right'},
      );
      doc.text(fmtNumIt(sr.orderUnits, 0), 137, y, {align: 'right'});
      doc.text(fmtPctIt(sr.orderPct), 156, y, {align: 'right'});
      doc.text(
        sr.deltaPp !== null ? `${sr.deltaPp >= 0 ? '+' : ''}${fmtNumIt(sr.deltaPp, 1)} pp` : '—',
        176,
        y,
        {align: 'right'},
      );
      doc.text(
        sr.relativeIndex !== null ? fmtNumIt(sr.relativeIndex, 2) : '—',
        194.5,
        y,
        {align: 'right'},
      );
      y += 4.0;
    });

    // Category size total row
    y = ensureSpace(doc, y, 4.8, fonts, copy, blueprint, marketLabel, retailerName);
    doc.setFillColor(...TOTAL_ROW_RGB);
    doc.rect(14, y - 2.8, 182, 4.2, 'F');
    doc.setFont(fonts.sans, 'bold');
    doc.setTextColor(...NAVY_RGB);
    doc.text(`${copy.totalRow} ${sec.sectionTitle}`.slice(0, 28), 15.5, y);
    doc.text(fmtNumIt(sec.histPurchasedTotal, 0), 66, y, {align: 'right'});
    doc.text(fmtNumIt(sec.histSoldTotal, 0), 83, y, {align: 'right'});
    doc.text(fmtPctIt(totalCatSt), 100, y, {align: 'right'});
    const hasTargetCurve = sec.rows.some((r) => r.targetCurvePct !== null);
    doc.text(hasTargetCurve ? '100,0%' : '—', 119, y, {align: 'right'});
    doc.text(fmtNumIt(sec.orderUnits, 0), 137, y, {align: 'right'});
    doc.text(
      sec.orderUnits > 0 && sec.hasExplicitOrderSizes ? '100,0%' : '—',
      156,
      y,
      {align: 'right'},
    );
    doc.text(
      hasTargetCurve && sec.orderUnits > 0 && sec.hasExplicitOrderSizes ? '0,0 pp' : '—',
      176,
      y,
      {align: 'right'},
    );
    doc.text('—', 194.5, y, {align: 'right'});
    y += 4.2;

    if (sec.unsizedStockNote) {
      doc.setFont(fonts.sans, 'normal');
      doc.setFontSize(5.7);
      doc.setTextColor(...MUTED_RGB);
      const noteLines = doc.splitTextToSize(sec.unsizedStockNote, 180) as string[];
      y = ensureSpace(doc, y, noteLines.length * 3.1 + 1.5, fonts, copy, blueprint, marketLabel, retailerName);
      doc.text(noteLines, 14, y);
      y += noteLines.length * 3.1 + 1.8;
    } else {
      y += 1.4;
    }
  }

  // Stockouts Summary
  y = ensureSpace(doc, y, 14, fonts, copy, blueprint, marketLabel, retailerName);
  doc.setFont(fonts.sans, 'bold');
  doc.setFontSize(7.1);
  doc.setTextColor(...CAMEL_RGB);
  doc.text(copy.p3StockoutsTitle, 14, y);
  y += 4.2;
  if (blueprint.pillar3SizeCurve.stockouts.length === 0) {
    doc.setFont(fonts.sans, 'normal');
    doc.setFontSize(6.6);
    doc.setTextColor(...MUTED_RGB);
    doc.text(copy.p3NoStockouts, 14, y);
    y += 5;
  } else {
    const stc = copy.p3StockCols;
    doc.setFillColor(...NAVY_RGB);
    doc.rect(14, y - 3.0, 182, 4.5, 'F');
    doc.setFontSize(6.1);
    doc.setTextColor(251, 249, 245);
    doc.text(stc[0], 15.5, y);
    doc.text(stc[1], 74, y);
    doc.text(stc[2], 106, y, {align: 'right'});
    doc.text(stc[3], 130, y, {align: 'right'});
    doc.text(stc[4], 156, y, {align: 'right'});
    doc.text(stc[5], 194.5, y, {align: 'right'});
    y += 4.2;
    doc.setFont(fonts.sans, 'normal');
    doc.setFontSize(6.3);
    for (const s of blueprint.pillar3SizeCurve.stockouts.slice(0, 14)) {
      y = ensureSpace(doc, y, 4.2, fonts, copy, blueprint, marketLabel, retailerName);
      doc.setTextColor(...ESPRESSO_RGB);
      doc.text(s.category, 15.5, y);
      doc.text(s.size, 74, y);
      doc.text(fmtNumIt(s.purchased, 0), 106, y, {align: 'right'});
      doc.text(fmtNumIt(s.sold, 0), 130, y, {align: 'right'});
      doc.text(fmtPctIt(s.stPct), 156, y, {align: 'right'});
      doc.setTextColor(...(s.priorityHigh8w ? MISSING_RED_RGB : AMBER_RGB));
      doc.text(s.priorityHigh8w ? copy.p3Priority8w : 'STD', 194.5, y, {align: 'right'});
      y += 4.0;
    }
    y += 2;
  }

  y = drawTopModelsTable(
    doc,
    fonts,
    copy,
    blueprint,
    marketLabel,
    retailerName,
    y,
    '4.3',
    blueprint.pillar3SizeCurve.topModels,
  );

  // --- 4.4 Colori & Pacchetti ---
  y = ensureSpace(doc, y, 30, fonts, copy, blueprint, marketLabel, retailerName);
  y = drawSubHeading(doc, fonts, y, copy.p4Title);
  const p4 = blueprint.pillar4Colors;
  doc.setFont(fonts.sans, 'bold');
  doc.setFontSize(6.7);
  doc.setTextColor(...NAVY_RGB);
  doc.text(
    copy.p4SplitSummary(
      fmtPctIt(p4.continuativiPct),
      fmtEurIt(p4.continuativiCost),
      fmtPctIt(p4.modaPct),
      fmtEurIt(p4.modaCost),
      fmtEurIt(p4.metalliCost),
    ),
    14,
    y,
  );
  y += 4.8;

  const p4c = copy.p4Cols;
  doc.setFillColor(...NAVY_RGB);
  doc.rect(14, y - 3.0, 182, 4.6, 'F');
  doc.setFontSize(6.0);
  doc.setTextColor(251, 249, 245);
  doc.text(p4c[0], 15.5, y);
  doc.text(p4c[1], 62, y);
  doc.text(p4c[2], 90, y, {align: 'right'});
  doc.text(p4c[3], 106, y, {align: 'right'});
  doc.text(p4c[4], 122, y, {align: 'right'});
  doc.text(p4c[5], 135, y, {align: 'right'});
  doc.text(p4c[6], 147, y, {align: 'right'});
  doc.text(p4c[7], 162, y, {align: 'right'});
  doc.text(p4c[8], 181, y, {align: 'right'});
  doc.text(p4c[9], 194.5, y, {align: 'right'});
  y += 4.3;

  let p4SumU = 0;
  let p4SumCost = 0;
  let p4SumPurch = 0;
  let p4SumSold = 0;
  p4.families.forEach((f, idx) => {
    p4SumU += f.orderUnits;
    p4SumCost += f.orderCost;
    p4SumPurch += f.histPurchased;
    p4SumSold += f.histSold;
    y = ensureSpace(doc, y, 4.2, fonts, copy, blueprint, marketLabel, retailerName);
    if (idx % 2 === 1) {
      doc.setFillColor(...CREAM_BG_RGB);
      doc.rect(14, y - 2.8, 182, 3.9, 'F');
    }
    doc.setFont(fonts.sans, 'normal');
    doc.setFontSize(6.2);
    doc.setTextColor(...ESPRESSO_RGB);
    doc.text(f.family.slice(0, 22), 15.5, y);
    doc.text(f.kind.toUpperCase().slice(0, 12), 62, y);
    doc.text(fmtNumIt(f.histPurchased, 0), 90, y, {align: 'right'});
    doc.text(fmtNumIt(f.histSold, 0), 106, y, {align: 'right'});
    doc.text(fmtPctIt(f.histStPct), 122, y, {align: 'right'});
    doc.text(String(f.orderModels), 135, y, {align: 'right'});
    doc.text(String(f.orderCategories), 147, y, {align: 'right'});
    doc.text(fmtNumIt(f.orderUnits, 0), 162, y, {align: 'right'});
    doc.text(fmtEurIt(f.orderCost), 181, y, {align: 'right'});
    doc.setFont(fonts.sans, 'bold');
    doc.setTextColor(...statusRgb(f.status));
    doc.text(copy.statusLabels[f.status], 194.5, y, {align: 'right'});
    y += 4.0;
  });

  // Pillar 4 Total row
  y = ensureSpace(doc, y, 5.2, fonts, copy, blueprint, marketLabel, retailerName);
  doc.setFillColor(...TOTAL_ROW_RGB);
  doc.rect(14, y - 2.8, 182, 4.4, 'F');
  doc.setFont(fonts.sans, 'bold');
  doc.setFontSize(6.4);
  doc.setTextColor(...NAVY_RGB);
  doc.text(copy.totalRow, 15.5, y);
  doc.text(fmtNumIt(p4SumPurch, 0), 90, y, {align: 'right'});
  doc.text(fmtNumIt(p4SumSold, 0), 106, y, {align: 'right'});
  const p4SumStPct = p4SumPurch > 0 ? (p4SumSold / p4SumPurch) * 100 : null;
  doc.text(fmtPctIt(p4SumStPct), 122, y, {align: 'right'});
  doc.text(fmtNumIt(p4SumU, 0), 162, y, {align: 'right'});
  doc.text(fmtEurIt(p4SumCost, true), 181, y, {align: 'right'});
  y += 5.4;

  // Orphans
  y = ensureSpace(doc, y, 12, fonts, copy, blueprint, marketLabel, retailerName);
  doc.setFont(fonts.sans, 'bold');
  doc.setFontSize(7.0);
  doc.setTextColor(...CAMEL_RGB);
  doc.text(copy.p4OrphansTitle, 14, y);
  y += 4.2;
  if (p4.orphans.length === 0) {
    doc.setFont(fonts.sans, 'normal');
    doc.setFontSize(6.5);
    doc.setTextColor(...MUTED_RGB);
    doc.text(copy.p4NoOrphans, 14, y);
    y += 4.5;
  } else {
    doc.setFont(fonts.sans, 'normal');
    doc.setFontSize(6.3);
    for (const orph of p4.orphans.slice(0, 12)) {
      const line = `• [${orph.family}] #${orph.styleNumber} ${orph.styleName} (${orph.category}, ${orph.deliveryScope}) — ${fmtNumIt(orph.units, 0)} ${copy.unitLbl} · ${fmtEurIt(orph.costEur)} — ${orph.reason}${orph.hasNeutralMitigant ? ` (${copy.p4MitigantYes})` : ''}`;
      const wrapped = doc.splitTextToSize(line, 180) as string[];
      y = ensureSpace(doc, y, wrapped.length * 3.5 + 1, fonts, copy, blueprint, marketLabel, retailerName);
      doc.setTextColor(...AMBER_RGB);
      doc.text(wrapped, 14, y);
      y += wrapped.length * 3.5 + 0.8;
    }
  }
  if (p4.coreContinuativiGaps.length > 0) {
    const gTxt = `${copy.p4CoreGapsTitle} ${p4.coreContinuativiGaps.join(', ')}`;
    const wrapped = doc.splitTextToSize(gTxt, 180) as string[];
    y = ensureSpace(doc, y, wrapped.length * 3.5 + 2, fonts, copy, blueprint, marketLabel, retailerName);
    doc.setFont(fonts.sans, 'bold');
    doc.setFontSize(6.5);
    doc.setTextColor(...MISSING_RED_RGB);
    doc.text(wrapped, 14, y);
    y += wrapped.length * 3.5 + 2;
  }

  y = drawTopModelsTable(
    doc,
    fonts,
    copy,
    blueprint,
    marketLabel,
    retailerName,
    y,
    '4.4',
    p4.topModels,
  );

  // --- 4.5 Architettura Prezzi ---
  y = ensureSpace(doc, y, 28, fonts, copy, blueprint, marketLabel, retailerName);
  y = drawSubHeading(doc, fonts, y, copy.p5Title);
  const p5 = blueprint.pillar5PriceArch;
  if (!p5.calculable) {
    const rLines = doc.splitTextToSize(
      `${copy.p5NotCalcTitle}: ${p5.missingReason ?? ''}`,
      174,
    ) as string[];
    const bh = 6 + rLines.length * 3.6;
    doc.setFillColor(255, 249, 237);
    doc.setDrawColor(252, 211, 77);
    doc.rect(14, y, 182, bh, 'FD');
    doc.setFont(fonts.sans, 'bold');
    doc.setFontSize(6.8);
    doc.setTextColor(...AMBER_RGB);
    doc.text(rLines, 18, y + 4.8);
    y += bh + 4;
  } else {
    doc.setFont(fonts.sans, 'bold');
    doc.setFontSize(6.8);
    doc.setTextColor(...(p5.inflationAlert ? AMBER_RGB : NAVY_RGB));
    doc.text(
      copy.p5AvgRetail(
        fmtEurIt(p5.histAvgRetail, true),
        fmtEurIt(p5.orderAvgRetail, true),
        p5.inflationPct !== null
          ? `${p5.inflationPct >= 0 ? '+' : ''}${fmtNumIt(p5.inflationPct, 1)}%`
          : 'N/D',
      ),
      14,
      y,
    );
    y += 4.5;

    if (p5.thresholds.length > 0) {
      doc.setFont(fonts.sans, 'bold');
      doc.setFontSize(6.6);
      doc.setTextColor(...CAMEL_RGB);
      doc.text(copy.p5ThresholdsTitle, 14, y);
      y += 4;
      const thc = copy.p5ThreshCols;
      doc.setFillColor(...NAVY_RGB);
      doc.rect(14, y - 3.0, 182, 4.5, 'F');
      doc.setFontSize(6.1);
      doc.setTextColor(251, 249, 245);
      doc.text(thc[0], 15.5, y);
      doc.text(thc[1], 112, y, {align: 'right'});
      doc.text(thc[2], 156, y, {align: 'right'});
      doc.text(thc[3], 194.5, y, {align: 'right'});
      y += 4.2;
      doc.setFont(fonts.sans, 'normal');
      doc.setFontSize(6.3);
      let threshSoldSum = 0;
      for (const th of p5.thresholds) {
        threshSoldSum += th.histSoldUnits;
        y = ensureSpace(doc, y, 4.2, fonts, copy, blueprint, marketLabel, retailerName);
        doc.setTextColor(...ESPRESSO_RGB);
        doc.text(th.category, 15.5, y);
        doc.text(fmtEurIt(th.entryMax, true), 112, y, {align: 'right'});
        doc.text(fmtEurIt(th.coreMax, true), 156, y, {align: 'right'});
        doc.text(fmtNumIt(th.histSoldUnits, 0), 194.5, y, {align: 'right'});
        y += 4.0;
      }
      y = ensureSpace(doc, y, 4.8, fonts, copy, blueprint, marketLabel, retailerName);
      doc.setFillColor(...TOTAL_ROW_RGB);
      doc.rect(14, y - 2.8, 182, 4.2, 'F');
      doc.setFont(fonts.sans, 'bold');
      doc.setTextColor(...NAVY_RGB);
      doc.text(copy.totalRow, 15.5, y);
      doc.text(fmtNumIt(threshSoldSum, 0), 194.5, y, {align: 'right'});
      y += 5.0;
    }

    const tc = copy.p5TierCols;
    y = ensureSpace(doc, y, 16, fonts, copy, blueprint, marketLabel, retailerName);
    doc.setFillColor(...NAVY_RGB);
    doc.rect(14, y - 3.0, 182, 4.5, 'F');
    doc.setFont(fonts.sans, 'bold');
    doc.setFontSize(6.1);
    doc.setTextColor(251, 249, 245);
    doc.text(tc[0], 15.5, y);
    doc.text(tc[1], 66, y, {align: 'right'});
    doc.text(tc[2], 88, y, {align: 'right'});
    doc.text(tc[3], 110, y, {align: 'right'});
    doc.text(tc[4], 132, y, {align: 'right'});
    doc.text(tc[5], 158, y, {align: 'right'});
    doc.text(tc[6], 178, y, {align: 'right'});
    doc.text(tc[7], 194.5, y, {align: 'right'});
    y += 4.3;

    let tSumU = 0;
    let tSumC = 0;
    let tSumHistShare = 0;
    doc.setFontSize(6.3);
    p5.tiers.forEach((tr, idx) => {
      tSumU += tr.orderUnits;
      tSumC += tr.orderCost;
      tSumHistShare += tr.histSharePct ?? 0;
      y = ensureSpace(doc, y, 4.2, fonts, copy, blueprint, marketLabel, retailerName);
      if (idx % 2 === 1) {
        doc.setFillColor(...CREAM_BG_RGB);
        doc.rect(14, y - 2.8, 182, 3.9, 'F');
      }
      doc.setFont(fonts.sans, 'normal');
      doc.setTextColor(...ESPRESSO_RGB);
      doc.text(tr.tier, 15.5, y);
      doc.text(fmtPctIt(tr.histSharePct), 66, y, {align: 'right'});
      doc.text(fmtPctIt(tr.histStPct), 88, y, {align: 'right'});
      doc.text(fmtNumIt(tr.orderUnits, 0), 110, y, {align: 'right'});
      doc.text(fmtPctIt(tr.orderSharePct), 132, y, {align: 'right'});
      doc.text(fmtEurIt(tr.orderCost), 158, y, {align: 'right'});
      doc.text(
        tr.deltaPp !== null ? `${tr.deltaPp >= 0 ? '+' : ''}${fmtNumIt(tr.deltaPp, 1)} pp` : 'N/D',
        178,
        y,
        {align: 'right'},
      );
      doc.setFont(fonts.sans, 'bold');
      doc.setTextColor(...statusRgb(tr.status));
      doc.text(copy.statusLabels[tr.status], 194.5, y, {align: 'right'});
      y += 4.0;
    });
    y = ensureSpace(doc, y, 5.2, fonts, copy, blueprint, marketLabel, retailerName);
    doc.setFillColor(...TOTAL_ROW_RGB);
    doc.rect(14, y - 2.8, 182, 4.4, 'F');
    doc.setFont(fonts.sans, 'bold');
    doc.setTextColor(...NAVY_RGB);
    doc.text(copy.totalRow, 15.5, y);
    doc.text(tSumHistShare > 0 ? '100,0%' : 'N/D', 66, y, {align: 'right'});
    doc.text(fmtPctIt(p5.totalHistStPct ?? null), 88, y, {align: 'right'});
    doc.text(fmtNumIt(tSumU, 0), 110, y, {align: 'right'});
    doc.text(tSumU > 0 ? '100,0%' : '—', 132, y, {align: 'right'});
    doc.text(fmtEurIt(tSumC, true), 158, y, {align: 'right'});
    doc.text('0,0 pp', 178, y, {align: 'right'});
    y += 5.0;
  }

  doc.setFont(fonts.sans, 'normal');
  doc.setFontSize(6.5);
  doc.setTextColor(...MUTED_RGB);
  const elLines = doc.splitTextToSize(p5.entryLookNote, 180) as string[];
  y = ensureSpace(doc, y, elLines.length * 3.5 + 2, fonts, copy, blueprint, marketLabel, retailerName);
  doc.text(elLines, 14, y);
  y += elLines.length * 3.5 + 3;

  y = drawTopModelsTable(
    doc,
    fonts,
    copy,
    blueprint,
    marketLabel,
    retailerName,
    y,
    '4.5',
    p5.topModels,
  );

  // =========================================================================
  // 5. DATI NON CALCOLABILI, ASSUNZIONI E METODOLOGIA
  // =========================================================================
  y = ensureSpace(doc, y, 36, fonts, copy, blueprint, marketLabel, retailerName);
  y = drawSectionHeading(doc, fonts, y, copy.s5Title);
  const s5 = blueprint.section5Notes;
  const printListBlock = (heading: string, items: string[], limit = 10) => {
    if (items.length === 0) return;
    y = ensureSpace(doc, y, 10, fonts, copy, blueprint, marketLabel, retailerName);
    doc.setFont(fonts.sans, 'bold');
    doc.setFontSize(6.9);
    doc.setTextColor(...NAVY_RGB);
    doc.text(heading, 14, y);
    y += 3.8;
    doc.setFont(fonts.sans, 'normal');
    doc.setFontSize(6.4);
    doc.setTextColor(...ESPRESSO_RGB);
    for (const item of items.slice(0, limit)) {
      const wrapped = doc.splitTextToSize(`• ${item}`, 180) as string[];
      y = ensureSpace(doc, y, wrapped.length * 3.4 + 0.8, fonts, copy, blueprint, marketLabel, retailerName);
      doc.text(wrapped, 14, y);
      y += wrapped.length * 3.4 + 0.6;
    }
    y += 1.8;
  };

  printListBlock(copy.s5NonCalc, s5.nonCalculable, 12);
  printListBlock(
    copy.s5ToVerify,
    s5.toVerifyProducts.map(
      (p) => `#${p.styleNumber} ${p.styleName} — ${fmtNumIt(p.units, 0)} ${copy.unitLbl} · ${fmtEurIt(p.costEur)}`,
    ),
    10,
  );
  printListBlock(copy.s5Assumptions, s5.assumptions, 12);
  printListBlock(copy.s5Mappings, s5.colorMappingSummary, 10);
  printListBlock(copy.s5Methods, s5.methodologyLines, 10);

  // =========================================================================
  // 6. FILE ORDINE RIVISTO & RICONCILIAZIONE
  // =========================================================================
  y = ensureSpace(doc, y, 32, fonts, copy, blueprint, marketLabel, retailerName);
  y = drawSectionHeading(doc, fonts, y, copy.s6Title);
  const excelFilename = buildRevisedOrderExcelFilename(retailerName);
  const excelNoteLines = doc.splitTextToSize(
    copy.s6ExcelNote(
      excelFilename,
      blueprint.revisedOrderLines.length,
      blueprint.simulation.after.units - blueprint.simulation.before.units,
      fmtEurIt(blueprint.simulation.budgetDeltaEur, true),
    ),
    180,
  ) as string[];
  doc.setFont(fonts.sans, 'normal');
  doc.setFontSize(6.8);
  doc.setTextColor(...ESPRESSO_RGB);
  doc.text(excelNoteLines, 14, y);
  y += excelNoteLines.length * 3.6 + 3;

  if (reconciliation) {
    drawBlueprintReconciliationAudit(
      doc,
      fonts,
      copy,
      blueprint,
      marketLabel,
      retailerName,
      reconciliation,
      y,
    );
  }

  return {
    fonts,
    addPage: () => {
      doc.addPage();
      drawBlueprintHeader(doc, fonts, copy, blueprint, marketLabel, retailerName);
      return 35;
    },
  };
}

export async function buildRevisedOrderWorkbook(
  blueprint: PmBlueprintReport,
): Promise<ExcelJS.Workbook> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Garderobe Product Manager';
  wb.created = new Date();

  const headerFill: ExcelJS.Fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: {argb: 'FF1B2A4A'},
  };
  const headerFont: Partial<ExcelJS.Font> = {
    bold: true,
    color: {argb: 'FFFBF9F5'},
    size: 10,
  };
  const totalFill: ExcelJS.Fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: {argb: 'FFEDE3D2'},
  };
  const totalFont: Partial<ExcelJS.Font> = {
    bold: true,
    color: {argb: 'FF1B2A4A'},
    size: 10,
  };

  // Sheet 1: "Ordine"
  const wsOrdine = wb.addWorksheet('Ordine');
  wsOrdine.columns = [
    {header: 'Categoria', key: 'category', width: 20},
    {header: 'Style #', key: 'styleNumber', width: 14},
    {header: 'Modello', key: 'styleName', width: 32},
    {header: 'Colore', key: 'colorName', width: 20},
    {header: 'Taglia', key: 'size', width: 10},
    {header: 'Qtà Bozza', key: 'qtyDraft', width: 12},
    {header: 'Qtà Proposta', key: 'qtyProposed', width: 13},
    {header: 'Delta Pz', key: 'deltaQty', width: 11},
    {header: 'Costo Unit. €', key: 'unitCost', width: 14},
    {header: 'Costo Bozza €', key: 'costDraft', width: 15},
    {header: 'Costo Proposto €', key: 'costProposed', width: 16},
    {header: 'Delta Costo €', key: 'deltaCost', width: 14},
    {header: 'Retail Unit. €', key: 'unitRetail', width: 14},
    {header: 'Retail Bozza €', key: 'retailDraft', width: 15},
    {header: 'Retail Proposto €', key: 'retailProposed', width: 16},
    {header: 'Delta Retail €', key: 'deltaRetail', width: 14},
    {header: 'Motivazione', key: 'reason', width: 42},
  ];
  const r1 = wsOrdine.getRow(1);
  r1.fill = headerFill;
  r1.font = headerFont;
  r1.height = 22;

  let totDraft = 0;
  let totProp = 0;
  let totDelta = 0;
  let totDraftCost = 0;
  let totProposedCost = 0;
  let totDeltaCost = 0;
  let totDraftRetail = 0;
  let totProposedRetail = 0;
  let totDeltaRetail = 0;
  let hasAnyRetail = false;

  for (const ln of blueprint.revisedOrderLines) {
    const lineCostDraft = ln.qtyDraft * ln.unitCost;
    const lineCostProposed = ln.qtyProposed * ln.unitCost;
    const lineRetailDraft = ln.unitRetail !== null ? ln.qtyDraft * ln.unitRetail : null;
    const lineRetailProposed = ln.unitRetail !== null ? ln.qtyProposed * ln.unitRetail : null;
    if (lineRetailDraft !== null && lineRetailProposed !== null) {
      hasAnyRetail = true;
      totDraftRetail += lineRetailDraft;
      totProposedRetail += lineRetailProposed;
    }

    totDraft += ln.qtyDraft;
    totProp += ln.qtyProposed;
    totDelta += ln.deltaQty;
    totDraftCost += lineCostDraft;
    totProposedCost += lineCostProposed;
    totDeltaCost += ln.deltaCost;
    totDeltaRetail += ln.deltaRetail ?? 0;

    wsOrdine.addRow({
      category: ln.category,
      styleNumber: ln.styleNumber,
      styleName: ln.styleName,
      colorName: ln.colorName,
      size: ln.size,
      qtyDraft: ln.qtyDraft,
      qtyProposed: ln.qtyProposed,
      deltaQty: ln.deltaQty,
      unitCost: Number(ln.unitCost.toFixed(2)),
      costDraft: Number(lineCostDraft.toFixed(2)),
      costProposed: Number(lineCostProposed.toFixed(2)),
      deltaCost: Number(ln.deltaCost.toFixed(2)),
      unitRetail: ln.unitRetail !== null ? Number(ln.unitRetail.toFixed(2)) : null,
      retailDraft: lineRetailDraft !== null ? Number(lineRetailDraft.toFixed(2)) : null,
      retailProposed: lineRetailProposed !== null ? Number(lineRetailProposed.toFixed(2)) : null,
      deltaRetail: ln.deltaRetail !== null ? Number(ln.deltaRetail.toFixed(2)) : null,
      reason: ln.reason,
    });
  }

  const totRow = wsOrdine.addRow({
    category: `TOTALE (${blueprint.revisedOrderLines.length} righe)`,
    styleNumber: '',
    styleName: '',
    colorName: '',
    size: '',
    qtyDraft: totDraft,
    qtyProposed: totProp,
    deltaQty: totDelta,
    unitCost: '',
    costDraft: Number(totDraftCost.toFixed(2)),
    costProposed: Number(totProposedCost.toFixed(2)),
    deltaCost: Number(totDeltaCost.toFixed(2)),
    unitRetail: '',
    retailDraft: hasAnyRetail ? Number(totDraftRetail.toFixed(2)) : null,
    retailProposed: hasAnyRetail ? Number(totProposedRetail.toFixed(2)) : null,
    deltaRetail: hasAnyRetail ? Number(totDeltaRetail.toFixed(2)) : null,
    reason: blueprint.simulation.recheckNote,
  });
  totRow.fill = totalFill;
  totRow.font = totalFont;

  // Sheet 2: "Simulazione"
  const wsSim = wb.addWorksheet('Simulazione');
  wsSim.columns = [
    {header: 'Metrica', key: 'metric', width: 34},
    {header: 'PRIMA (Bozza)', key: 'before', width: 22},
    {header: 'DOPO (Simulazione)', key: 'after', width: 22},
    {header: 'Delta / Note', key: 'delta', width: 36},
  ];
  const sr1 = wsSim.getRow(1);
  sr1.fill = headerFill;
  sr1.font = headerFont;
  sr1.height = 22;

  const {before: bS, after: aS} = blueprint.simulation;
  const simEntries: Array<[string, string | number | null, string | number | null, string]> = [
    ['Pezzi Totali', bS.units, aS.units, `${aS.units - bS.units >= 0 ? '+' : ''}${aS.units - bS.units} pz`],
    [
      'Budget OTB a Costo (€)',
      Number(bS.costEur.toFixed(2)),
      Number(aS.costEur.toFixed(2)),
      `${blueprint.simulation.budgetDeltaEur >= 0 ? '+' : ''}${blueprint.simulation.budgetDeltaEur.toFixed(2)} EUR (${blueprint.simulation.budgetDeltaPct.toFixed(2)}%)`,
    ],
    [
      'Valore Retail (€)',
      bS.retailEur !== null ? Number(bS.retailEur.toFixed(2)) : 'NON CALCOLABILE',
      aS.retailEur !== null ? Number(aS.retailEur.toFixed(2)) : 'NON CALCOLABILE',
      bS.retailEur !== null && aS.retailEur !== null
        ? `${(aS.retailEur - bS.retailEur).toFixed(2)} EUR`
        : 'Retail assente',
    ],
    [
      'Tops : Bottoms (Unità)',
      fmtRatioIt(bS.topsBottomsUnitsRatio),
      fmtRatioIt(aS.topsBottomsUnitsRatio),
      `Target ${fmtRatioIt(blueprint.pillar2TopBottom.targetRatio)}`,
    ],
    [
      'Tops : Bottoms (Valore)',
      fmtRatioIt(bS.topsBottomsValueRatio),
      fmtRatioIt(aS.topsBottomsValueRatio),
      'Esclusi Capispalla',
    ],
    [
      'Quota Fascia Top (% retail)',
      fmtPctIt(bS.topTierSharePct),
      fmtPctIt(aS.topTierSharePct),
      blueprint.pillar5PriceArch.calculable ? 'Terzili Retail PP' : 'NON CALCOLABILE',
    ],
  ];
  for (const [metric, before, after, delta] of simEntries) {
    wsSim.addRow({metric, before, after, delta});
  }

  wsSim.addRow({});
  const actHeader = wsSim.addRow({
    metric: 'PIANO D\'AZIONE BUYER (MAX 5)',
    before: 'Delta Pz / € Costo',
    after: 'Delta € Retail',
    delta: 'Rischio se ignorato / Confidenza',
  });
  actHeader.fill = totalFill;
  actHeader.font = totalFont;
  for (const act of blueprint.actions) {
    wsSim.addRow({
      metric: `${act.priority}. ${act.verbLabel}: ${act.actionText}`,
      before: `${act.deltaUnits >= 0 ? '+' : ''}${act.deltaUnits} pz / ${act.deltaCostEur.toFixed(2)} EUR`,
      after: act.deltaRetailEur !== null ? `${act.deltaRetailEur.toFixed(2)} EUR` : 'N/D',
      delta: `${act.riskIfSkipped} [${act.confidence}]`,
    });
  }

  return wb;
}
