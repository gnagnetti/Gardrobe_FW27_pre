import {Fragment, useEffect, useMemo, useRef, useState} from 'react';
import {
  AlertTriangle,
  Briefcase,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  ClipboardCheck,
  Database,
  FileDown,
  FileSpreadsheet,
  Globe,
  Layers,
  Palette,
  Printer,
  RefreshCw,
  RotateCcw,
  Ruler,
  Scale,
  Search,
  ShieldAlert,
  SlidersHorizontal,
  Trash2,
  TrendingUp,
  Upload,
  X,
} from 'lucide-react';
import {
  Bar,
  BarChart,
  CartesianGrid,
  Cell,
  ComposedChart,
  Legend,
  Line,
  Pie,
  PieChart,
  ReferenceLine,
  ResponsiveContainer,
  Scatter,
  ScatterChart,
  Tooltip,
  XAxis,
  YAxis,
  ZAxis,
} from 'recharts';
import {toast} from 'sonner';
import {
  exportProductManagerActiveTabPdf,
  exportProductManagerPdf,
  exportRevisedOrderExcel,
} from '../lib/exporters';
import {computePmBlueprintReport} from '../lib/pmBlueprint';
import {
  BENCHMARK_STORAGE_KEY,
  buildAuditOrdersFromCollection,
  DEFAULT_CUTOFF_LABEL,
  DEFAULT_HISTORICAL_CSV_NAME,
  DEFAULT_HISTORICAL_CSV_URL,
  exportAuditReportCsv,
  exportAuditReportXlsx,
  getSizeRank,
  parseAuditOrderFile,
  parseHistoricalCurveCsvText,
  parseHistoricalCurveFile,
  runOrderAudit,
} from '../lib/orderAudit';
import {formatEuro, formatEuroExact, parseSellOutSpreadsheet} from '../lib/parsers';
import {
  getSavedPmLang,
  PM_COPY,
  PM_LANG_OPTIONS,
  PM_LANG_STORAGE_KEY,
  PM_RISK_LABELS,
  type PmLang,
} from '../lib/pmI18n';
import {
  analyzeColorMatrix,
  analyzeDepthAndAssortment,
  analyzeSizeCurve,
  analyzeTopBottomRatio,
  extractSellOutRows,
  extractSpecificheOptions,
  simulateLongTailReallocation,
  type IdealCurveConfig,
  type MacroBlockId,
} from '../lib/productManager';
import {buildOrderReportReconciliation} from '../lib/analysis';
import type {MacroAnalisiCategory} from '../lib/macroAnalisiDb';
import type {
  AuditOrderRow,
  CollectionAnalysis,
  HistoricalBenchmarkState,
  OrderRow,
  OrderStats,
  PmColorClass,
  RefRow,
  SellOutColumnMap,
  SellOutParsedDataset,
} from '../types/garderobe';
import {Button, RemoteImage, cn} from './ui/Primitives';

type ActiveTab = 'sizes' | 'topBottom' | 'colors' | 'depth' | 'audit';
type ColorViewMode = 'blocks' | 'codes';
type AuditSubView = 'executive' | 'buyer';

const NAVY = '#1B2A4A';
const CAMEL = '#B68D4C';
const CHARCOAL = '#2B2825';
const SAGE = '#15803D';
const AMBER = '#B45309';
const CRIMSON = '#B91C1C';

export function ProductManagerModal({
  open,
  onOpenChange,
  orders,
  allOrders,
  orderStats,
  refRows,
  analysis,
  marketLabel,
}: {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  orders: OrderRow[];
  allOrders?: OrderRow[];
  orderStats?: OrderStats | null;
  refRows: RefRow[];
  analysis: CollectionAnalysis;
  marketLabel: string;
}) {
  const [lang, setLang] = useState<PmLang>(() => getSavedPmLang());
  const t = PM_COPY[lang];
  const riskLabels = PM_RISK_LABELS[lang];
  const numLocale = lang === 'en' ? 'en-US' : lang === 'ru' ? 'ru-RU' : 'it-IT';
  const pcsUnit = lang === 'en' ? 'pcs' : lang === 'ru' ? 'шт' : 'pz';
  const ofWord = lang === 'en' ? 'of' : lang === 'ru' ? 'из' : 'su';

  function handleLangChange(nextLang: PmLang) {
    setLang(nextLang);
    if (typeof window !== 'undefined') {
      try {
        window.localStorage.setItem(PM_LANG_STORAGE_KEY, nextLang);
      } catch {
        // ignore storage quota errors
      }
    }
  }

  const [activeTab, setActiveTab] = useState<ActiveTab>('sizes');
  const [specFilter, setSpecFilter] = useState<string>('all');
  const [idealConfig, setIdealConfig] = useState<IdealCurveConfig>({
    preset: 'all',
    centralBoost: 0,
    tailTrim: 0,
  });

  // Section B interactive color view mode, overrides & expanded blocks
  const [colorViewMode, setColorViewMode] = useState<ColorViewMode>('blocks');
  const [expandedBlocks, setExpandedBlocks] = useState<Record<string, boolean>>({});
  const [colorOverrides, setColorOverrides] = useState<
    Record<string, PmColorClass>
  >({});
  const [colorSearch, setColorSearch] = useState('');
  const [colorClassFilter, setColorClassFilter] = useState<'all' | PmColorClass>(
    'all',
  );
  const [clusterChartMetric, setClusterChartMetric] = useState<'value' | 'units'>(
    'value',
  );
  const [clusterChartColorMode, setClusterChartColorMode] = useState<
    'cluster' | 'variant'
  >('cluster');
  const [selectedColorCluster, setSelectedColorCluster] = useState<
    'all' | MacroBlockId
  >('all');

  // Section Top/Bottom filters
  const [tbMacroFilter, setTbMacroFilter] = useState<
    'all' | MacroAnalisiCategory | 'ALTRO'
  >('all');
  const [tbSkuSearch, setTbSkuSearch] = useState('');

  // Section C filters & What-If simulator
  const [skuSearch, setSkuSearch] = useState('');
  const [skuRiskFilter, setSkuRiskFilter] = useState<
    'all' | 'high' | 'medium' | 'iconic'
  >('all');
  const [cutPercent, setCutPercent] = useState(20);
  const [showReconciliationDetails, setShowReconciliationDetails] =
    useState(false);

  // Section D optional Sell-Out dataset & column mapper
  const sellOutInputRef = useRef<HTMLInputElement>(null);
  const [pendingDataset, setPendingDataset] =
    useState<SellOutParsedDataset | null>(null);
  const [pendingMap, setPendingMap] = useState<SellOutColumnMap | null>(null);
  const [activeSellOut, setActiveSellOut] =
    useState<SellOutParsedDataset | null>(null);
  const [mapperOpen, setMapperOpen] = useState(false);

  // Tab D: Audit Ordine vs. Curva Storica (1/12)
  const benchmarkInputRef = useRef<HTMLInputElement>(null);
  const auditOrderInputRef = useRef<HTMLInputElement>(null);
  const [benchmarkState, setBenchmarkState] =
    useState<HistoricalBenchmarkState>({
      rows: [],
      fileName: DEFAULT_HISTORICAL_CSV_NAME,
      cutOffLabel: DEFAULT_CUTOFF_LABEL,
      isDefault: true,
      isCleared: false,
    });
  const [benchmarkLoading, setBenchmarkLoading] = useState(false);
  const [confirmClearBenchmark, setConfirmClearBenchmark] = useState(false);

  const [customAuditOrders, setCustomAuditOrders] = useState<
    AuditOrderRow[] | null
  >(null);
  const [customAuditOrderName, setCustomAuditOrderName] = useState<
    string | null
  >(null);
  const [auditSubView, setAuditSubView] = useState<AuditSubView>('executive');
  const [auditFallbackStore, setAuditFallbackStore] =
    useState<string>('__AUTO__');
  const [auditFilterStore, setAuditFilterStore] = useState<string>('all');
  const [auditFilterCategory, setAuditFilterCategory] = useState<string>('all');
  const [auditFilterScale, setAuditFilterScale] = useState<string>('all');
  const [auditFilterStatus, setAuditFilterStatus] = useState<
    'all' | 'sovra_ordinato' | 'sotto_ordinato' | 'allineato' | 'conflict'
  >('all');

  async function loadDefaultHistoricalBenchmark(persistSave = true) {
    setBenchmarkLoading(true);
    try {
      const res = await fetch(DEFAULT_HISTORICAL_CSV_URL);
      if (!res.ok) {
        throw new Error(`HTTP ${res.status}`);
      }
      const text = await res.text();
      const rows = parseHistoricalCurveCsvText(text);
      const next: HistoricalBenchmarkState = {
        rows,
        fileName: DEFAULT_HISTORICAL_CSV_NAME,
        cutOffLabel: DEFAULT_CUTOFF_LABEL,
        isDefault: true,
        isCleared: false,
      };
      setBenchmarkState(next);
      setConfirmClearBenchmark(false);
      if (persistSave && typeof window !== 'undefined') {
        try {
          window.localStorage.setItem(
            BENCHMARK_STORAGE_KEY,
            JSON.stringify({status: 'default'}),
          );
        } catch {
          // ignore storage quota issues
        }
      }
    } catch (err) {
      console.error(err);
      toast.error(PM_COPY[lang].secD.restoreDbError);
    } finally {
      setBenchmarkLoading(false);
    }
  }

  useEffect(() => {
    if (typeof window === 'undefined') return;
    try {
      const raw = window.localStorage.getItem(BENCHMARK_STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw) as {
          status?: 'cleared' | 'custom' | 'default';
          fileName?: string;
          cutOffLabel?: string;
          rows?: HistoricalBenchmarkState['rows'];
        };
        if (parsed.status === 'cleared') {
          setBenchmarkState({
            rows: [],
            fileName: '',
            cutOffLabel: '',
            isDefault: false,
            isCleared: true,
          });
          return;
        }
        if (
          parsed.status === 'custom' &&
          Array.isArray(parsed.rows) &&
          parsed.rows.length > 0
        ) {
          setBenchmarkState({
            rows: parsed.rows,
            fileName: parsed.fileName || 'Curva Storica Personalizzata',
            cutOffLabel: parsed.cutOffLabel || 'Custom',
            isDefault: false,
            isCleared: false,
          });
          return;
        }
      }
    } catch {
      // ignore corrupted storage
    }
    void loadDefaultHistoricalBenchmark(false);
  }, []);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onOpenChange(false);
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onOpenChange]);

  const sellOutRows = useMemo(
    () => extractSellOutRows(activeSellOut),
    [activeSellOut],
  );

  const specOptions = useMemo(
    () => extractSpecificheOptions(orders, refRows, lang),
    [orders, refRows, lang],
  );

  const effectiveSpecFilter = useMemo(
    () => (specOptions.some((s) => s.id === specFilter) ? specFilter : 'all'),
    [specOptions, specFilter],
  );

  const activeSpecOption = useMemo(
    () =>
      specOptions.find((s) => s.id === effectiveSpecFilter) ?? {
        id: 'all',
        label: t.specAll,
        preset: 'all' as const,
        units: 0,
      },
    [specOptions, effectiveSpecFilter, t.specAll],
  );

  const sizeAnalysis = useMemo(
    () =>
      analyzeSizeCurve(
        orders,
        refRows,
        effectiveSpecFilter,
        idealConfig,
        sellOutRows,
        lang,
      ),
    [orders, refRows, effectiveSpecFilter, idealConfig, sellOutRows, lang],
  );

  const colorAnalysis = useMemo(
    () => analyzeColorMatrix(orders, refRows, colorOverrides, sellOutRows, lang),
    [orders, refRows, colorOverrides, sellOutRows, lang],
  );

  const depthAnalysis = useMemo(
    () =>
      analyzeDepthAndAssortment(orders, refRows, analysis, sellOutRows, lang),
    [orders, refRows, analysis, sellOutRows, lang],
  );

  const topBottomAnalysis = useMemo(
    () => analyzeTopBottomRatio(orders, refRows, lang, analysis, sellOutRows),
    [orders, refRows, lang, analysis, sellOutRows],
  );

  const fullSizeAnalysisForCheck = useMemo(
    () =>
      effectiveSpecFilter === 'all'
        ? sizeAnalysis
        : analyzeSizeCurve(orders, refRows, 'all', idealConfig, sellOutRows, lang),
    [effectiveSpecFilter, sizeAnalysis, orders, refRows, idealConfig, sellOutRows, lang],
  );

  const liveReconciliation = useMemo(
    () =>
      buildOrderReportReconciliation({
        orderStats,
        allOrders: allOrders ?? orders,
        scopeOrders: orders,
        reportBUnits: topBottomAnalysis.totalOrderedUnits,
        reportBValue: topBottomAnalysis.totalOrderedValue,
        reportCUnits: colorAnalysis.totalUnits,
        reportCValue: colorAnalysis.totalBudget,
        reportAUnits: fullSizeAnalysisForCheck.totalUnits,
        reportAValue: fullSizeAnalysisForCheck.totalValue,
      }),
    [
      orderStats,
      allOrders,
      orders,
      topBottomAnalysis.totalOrderedUnits,
      topBottomAnalysis.totalOrderedValue,
      colorAnalysis.totalUnits,
      colorAnalysis.totalBudget,
      fullSizeAnalysisForCheck.totalUnits,
      fullSizeAnalysisForCheck.totalValue,
    ],
  );

  const filteredTopBottomSkus = useMemo(() => {
    const q = tbSkuSearch.trim().toLowerCase();
    return topBottomAnalysis.orderedSkus.filter((item) => {
      if (tbMacroFilter !== 'all' && item.macroAnalisi !== tbMacroFilter) {
        return false;
      }
      if (!q) return true;
      return (
        item.styleName.toLowerCase().includes(q) ||
        item.styleNumber.toLowerCase().includes(q) ||
        item.colorName.toLowerCase().includes(q) ||
        item.sottogruppo.toLowerCase().includes(q)
      );
    });
  }, [topBottomAnalysis.orderedSkus, tbMacroFilter, tbSkuSearch]);

  const whatIf = useMemo(
    () => simulateLongTailReallocation(depthAnalysis, cutPercent),
    [depthAnalysis, cutPercent],
  );

  const filteredColors = useMemo(() => {
    const q = colorSearch.trim().toLowerCase();
    return colorAnalysis.entries.filter((c) => {
      if (colorClassFilter !== 'all' && c.classification !== colorClassFilter) {
        return false;
      }
      if (!q) return true;
      return (
        c.colorName.toLowerCase().includes(q) ||
        c.colorCode.toLowerCase().includes(q) ||
        c.macroBlockTitle.toLowerCase().includes(q) ||
        c.normalizedPrimary.toLowerCase().includes(q)
      );
    });
  }, [colorAnalysis.entries, colorSearch, colorClassFilter]);

  const filteredBlocks = useMemo(() => {
    const q = colorSearch.trim().toLowerCase();
    return colorAnalysis.macroBlocks.filter((b) => {
      if (colorClassFilter === 'carryover' && b.carryOverBudget <= 0 && b.defaultClass !== 'carryover') {
        return false;
      }
      if (colorClassFilter === 'fashion' && b.fashionBudget <= 0 && b.defaultClass !== 'fashion') {
        return false;
      }
      if (!q) return true;
      return (
        b.title.toLowerCase().includes(q) ||
        b.entries.some(
          (e) =>
            e.colorName.toLowerCase().includes(q) ||
            e.normalizedPrimary.toLowerCase().includes(q) ||
            e.colorCode.toLowerCase().includes(q),
        )
      );
    });
  }, [colorAnalysis.macroBlocks, colorSearch, colorClassFilter]);

  function toggleBlockExpanded(blockId: MacroBlockId) {
    setExpandedBlocks((prev) => ({...prev, [blockId]: !prev[blockId]}));
  }

  function setWholeBlockClassification(blockId: MacroBlockId, target: PmColorClass) {
    const block = colorAnalysis.macroBlocks.find((b) => b.id === blockId);
    if (!block) return;
    setColorOverrides((prev) => {
      const next = {...prev};
      for (const entry of block.entries) {
        next[entry.id] = target;
      }
      return next;
    });
  }

  const filteredSkus = useMemo(() => {
    const q = skuSearch.trim().toLowerCase();
    return depthAnalysis.skus.filter((s) => {
      if (skuRiskFilter === 'high' && s.risk !== 'high') return false;
      if (skuRiskFilter === 'medium' && s.risk !== 'medium') return false;
      if (skuRiskFilter === 'iconic' && !s.isIconic) return false;
      if (!q) return true;
      return (
        s.styleName.toLowerCase().includes(q) ||
        s.styleNumber.toLowerCase().includes(q) ||
        s.colorName.toLowerCase().includes(q) ||
        s.categoryLabel.toLowerCase().includes(q)
      );
    });
  }, [depthAnalysis.skus, skuSearch, skuRiskFilter]);

  const scatterGroups = useMemo(() => {
    const high: typeof depthAnalysis.skus = [];
    const medium: typeof depthAnalysis.skus = [];
    const low: typeof depthAnalysis.skus = [];
    for (const s of depthAnalysis.skus) {
      if (s.risk === 'high') high.push(s);
      else if (s.risk === 'medium') medium.push(s);
      else low.push(s);
    }
    return {high, medium, low};
  }, [depthAnalysis.skus]);

  const lowCoverageColors = useMemo(
    () => colorAnalysis.entries.filter((c) => c.lowCoverageAlert),
    [colorAnalysis.entries],
  );

  async function handleSellOutFileChange(file: File) {
    try {
      const parsed = await parseSellOutSpreadsheet(file);
      if (parsed.headers.length === 0 || parsed.rows.length === 0) {
        toast.error(t.sellOutEmptyError);
        return;
      }
      setPendingDataset(parsed);
      setPendingMap(parsed.mapping);
      setMapperOpen(true);
      toast.info(t.sellOutLoadedToast(file.name, parsed.rows.length));
    } catch (err) {
      console.error(err);
      toast.error(t.sellOutReadError);
    }
  }

  function applySellOutMapping() {
    if (!pendingDataset || !pendingMap) return;
    const mappedDataset: SellOutParsedDataset = {
      ...pendingDataset,
      mapping: pendingMap,
    };
    const extracted = extractSellOutRows(mappedDataset);
    if (extracted.length === 0) {
      toast.error(t.sellOutMapEmptyError);
      return;
    }
    setActiveSellOut(mappedDataset);
    setMapperOpen(false);
    toast.success(t.sellOutAppliedToast(extracted.length));
  }

  // Tab D Audit computations & file handlers
  const activeAuditOrderRows = useMemo(
    () =>
      customAuditOrders ??
      buildAuditOrdersFromCollection(orders, refRows, benchmarkState.rows),
    [customAuditOrders, orders, refRows, benchmarkState.rows],
  );

  const auditAnalysis = useMemo(
    () =>
      runOrderAudit(activeAuditOrderRows, benchmarkState.rows, {
        fallbackStoreCode: auditFallbackStore,
        lang,
      }),
    [activeAuditOrderRows, benchmarkState.rows, auditFallbackStore, lang],
  );

  const benchmarkStores = useMemo(() => {
    const map = new Map<string, string>();
    for (const r of benchmarkState.rows) {
      if (r.codiceNegozio.toUpperCase() === 'TRANSFER') continue;
      if (!map.has(r.codiceNegozio)) map.set(r.codiceNegozio, r.nomePuntoVendita);
    }
    return Array.from(map.entries()).map(([code, name]) => ({code, name}));
  }, [benchmarkState.rows]);

  const effectiveAuditStore = useMemo(
    () =>
      auditFilterStore === 'all' ||
      auditAnalysis.storeList.some((s) => s.code === auditFilterStore)
        ? auditFilterStore
        : 'all',
    [auditAnalysis.storeList, auditFilterStore],
  );

  const effectiveAuditCat = useMemo(
    () =>
      auditFilterCategory === 'all' ||
      auditAnalysis.categoryList.includes(auditFilterCategory)
        ? auditFilterCategory
        : 'all',
    [auditAnalysis.categoryList, auditFilterCategory],
  );

  const effectiveAuditScale = useMemo(
    () =>
      auditFilterScale === 'all' ||
      auditAnalysis.scaleList.includes(auditFilterScale)
        ? auditFilterScale
        : 'all',
    [auditAnalysis.scaleList, auditFilterScale],
  );

  const filteredAuditRows = useMemo(() => {
    return auditAnalysis.rows.filter((r) => {
      if (effectiveAuditStore !== 'all' && r.codiceNegozio !== effectiveAuditStore)
        return false;
      if (
        effectiveAuditCat !== 'all' &&
        r.categoriaMerceologica !== effectiveAuditCat
      )
        return false;
      if (effectiveAuditScale !== 'all' && r.scalaTaglie !== effectiveAuditScale)
        return false;
      if (auditFilterStatus === 'conflict' && r.conflictType === 'none')
        return false;
      if (
        auditFilterStatus !== 'all' &&
        auditFilterStatus !== 'conflict' &&
        r.status !== auditFilterStatus
      ) {
        return false;
      }
      return true;
    });
  }, [
    auditAnalysis.rows,
    effectiveAuditStore,
    effectiveAuditCat,
    effectiveAuditScale,
    auditFilterStatus,
  ]);

  const auditChartSlice = useMemo(() => {
    const candidateGroups = auditAnalysis.groups.filter((g) => {
      if (effectiveAuditStore !== 'all' && g.codiceNegozio !== effectiveAuditStore)
        return false;
      if (
        effectiveAuditCat !== 'all' &&
        g.categoriaMerceologica !== effectiveAuditCat
      )
        return false;
      if (effectiveAuditScale !== 'all' && g.scalaTaglie !== effectiveAuditScale)
        return false;
      return true;
    });

    if (candidateGroups.length === 0) {
      return {
        label: t.secD.noGroupSelected,
        data: [],
        orderUnits: 0,
        alignmentScore: 0,
      };
    }

    // Pick the primary matching group (largest ordered units within selected filter, or exact single group)
    const primaryScale =
      effectiveAuditScale !== 'all'
        ? effectiveAuditScale
        : candidateGroups.reduce((a, b) =>
            b.orderUnits > a.orderUnits ? b : a,
          ).scalaTaglie;

    const sameScaleGroups = candidateGroups.filter(
      (g) => g.scalaTaglie === primaryScale,
    );

    if (sameScaleGroups.length === 1) {
      const g = sameScaleGroups[0];
      return {
        label: `${g.nomePuntoVendita} · ${g.categoriaMerceologica} · ${g.scalaTaglie}`,
        data: g.rows.map((r) => ({
          taglia: r.taglia,
          curvaStoricaPct: r.curvaStoricaPct,
          curvaConsigliataPct: r.curvaConsigliataPct,
          quotaOrdinePct: r.quotaOrdinePct,
          qty: r.quantitaOrdineCaricato,
        })),
        orderUnits: g.orderUnits,
        alignmentScore: g.alignmentScore,
      };
    }

    // Weighted aggregation across multiple groups sharing the same Scala_Taglie
    const totalQty = sameScaleGroups.reduce((s, g) => s + g.orderUnits, 0);
    const bySize = new Map<
      string,
      {qty: number; histSum: number; consSum: number; wSum: number}
    >();
    for (const g of sameScaleGroups) {
      const w = Math.max(1, g.orderUnits);
      for (const r of g.rows) {
        const prev = bySize.get(r.taglia) ?? {
          qty: 0,
          histSum: 0,
          consSum: 0,
          wSum: 0,
        };
        prev.qty += r.quantitaOrdineCaricato;
        prev.histSum += r.curvaStoricaPct * w;
        prev.consSum += r.curvaConsigliataPct * w;
        prev.wSum += w;
        bySize.set(r.taglia, prev);
      }
    }

    const orderedKeys = Array.from(bySize.keys()).sort(
      (a, b) => getSizeRank(primaryScale, a) - getSizeRank(primaryScale, b),
    );

    let absDiff = 0;
    const data = orderedKeys.map((sz) => {
      const b = bySize.get(sz)!;
      const quotaOrdinePct =
        totalQty > 0 ? Number(((b.qty / totalQty) * 100).toFixed(1)) : 0;
      const curvaStoricaPct =
        b.wSum > 0 ? Number((b.histSum / b.wSum).toFixed(1)) : 0;
      const curvaConsigliataPct =
        b.wSum > 0 ? Number((b.consSum / b.wSum).toFixed(1)) : 0;
      absDiff += Math.abs(quotaOrdinePct - curvaConsigliataPct);
      return {
        taglia: sz,
        curvaStoricaPct,
        curvaConsigliataPct,
        quotaOrdinePct,
        qty: Math.round(b.qty),
      };
    });

    const catLabel =
      effectiveAuditCat !== 'all'
        ? effectiveAuditCat
        : t.secD.allCategoriesLabel;
    const storeLabel =
      effectiveAuditStore !== 'all'
        ? (auditAnalysis.storeList.find((s) => s.code === effectiveAuditStore)
            ?.name ?? effectiveAuditStore)
        : t.secD.allStoresLabel;

    return {
      label: `${storeLabel} · ${catLabel} · ${primaryScale} (${t.secD.aggregatedSuffix})`,
      data,
      orderUnits: totalQty,
      alignmentScore: Number(
        Math.max(0, 100 - absDiff / 2).toFixed(1),
      ),
    };
  }, [
    auditAnalysis.groups,
    auditAnalysis.storeList,
    effectiveAuditStore,
    effectiveAuditCat,
    effectiveAuditScale,
    t.secD.noGroupSelected,
    t.secD.allCategoriesLabel,
    t.secD.allStoresLabel,
    t.secD.aggregatedSuffix,
  ]);

  async function handleBenchmarkUpload(file: File) {
    try {
      const rows = await parseHistoricalCurveFile(file);
      const next: HistoricalBenchmarkState = {
        rows,
        fileName: file.name,
        cutOffLabel: new Date().toLocaleDateString(numLocale),
        isDefault: false,
        isCleared: false,
      };
      setBenchmarkState(next);
      setConfirmClearBenchmark(false);
      if (typeof window !== 'undefined') {
        try {
          window.localStorage.setItem(
            BENCHMARK_STORAGE_KEY,
            JSON.stringify({
              status: 'custom',
              fileName: next.fileName,
              cutOffLabel: next.cutOffLabel,
              rows,
            }),
          );
        } catch {
          // ignore localStorage overflow on very large files
        }
      }
      toast.success(t.secD.uploadCurveToast(file.name, rows.length));
    } catch (err) {
      const msg =
        err instanceof Error ? err.message : t.secD.uploadCurveError;
      toast.error(msg);
    }
  }

  function handleClearBenchmarkConfirmed() {
    setBenchmarkState({
      rows: [],
      fileName: '',
      cutOffLabel: '',
      isDefault: false,
      isCleared: true,
    });
    setConfirmClearBenchmark(false);
    if (typeof window !== 'undefined') {
      try {
        window.localStorage.setItem(
          BENCHMARK_STORAGE_KEY,
          JSON.stringify({status: 'cleared'}),
        );
      } catch {
        // ignore
      }
    }
    toast.info(t.secD.clearedToast);
  }

  async function handleAuditOrderUpload(file: File) {
    try {
      const rows = await parseAuditOrderFile(file);
      setCustomAuditOrders(rows);
      setCustomAuditOrderName(file.name);
      setAuditFilterStore('all');
      setAuditFilterCategory('all');
      setAuditFilterScale('all');
      toast.success(t.secD.uploadOrderToast(file.name, rows.length));
    } catch (err) {
      const msg =
        err instanceof Error ? err.message : t.secD.uploadOrderError;
      toast.error(msg);
    }
  }

  const clusteredColorChartData = useMemo(() => {
    const entries = colorAnalysis.clusteredEntries.filter((e) => {
      if (
        selectedColorCluster !== 'all' &&
        e.macroBlockId !== selectedColorCluster
      ) {
        return false;
      }
      return clusterChartMetric === 'value' ? e.value > 0 : e.units > 0;
    });
    return entries.map((e) => ({
      ...e,
      shortLabel:
        e.colorName.length > 20 ? `${e.colorName.slice(0, 18)}…` : e.colorName,
      barFill:
        clusterChartColorMode === 'cluster'
          ? e.clusterSwatchHex
          : e.swatchHex,
      metricVal: clusterChartMetric === 'value' ? Math.round(e.value) : e.units,
    }));
  }, [
    colorAnalysis.clusteredEntries,
    selectedColorCluster,
    clusterChartMetric,
    clusterChartColorMode,
  ]);

  if (!open) return null;

  const donutData = [
    {
      name: t.secB.standardLabel,
      value: Math.round(colorAnalysis.carryOverBudget),
      pct: colorAnalysis.carryOverPct,
      fill: NAVY,
    },
    {
      name: t.secB.fashionLabel,
      value: Math.round(colorAnalysis.fashionBudget),
      pct: colorAnalysis.fashionPct,
      fill: CAMEL,
    },
  ];

  const trafficColorTone =
    colorAnalysis.trafficLight.status === 'green'
      ? {
          dotBg: 'bg-emerald-700',
          text: 'text-emerald-800',
          boxBg: 'bg-emerald-50/60 border-emerald-300',
        }
      : colorAnalysis.trafficLight.status === 'yellow'
        ? {
            dotBg: 'bg-amber-600',
            text: 'text-amber-800',
            boxBg: 'bg-amber-50/70 border-amber-300',
          }
        : {
            dotBg: 'bg-red-700',
            text: 'text-red-800',
            boxBg: 'bg-red-50/70 border-red-300',
          };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-label={t.modalAria}
      className="fixed inset-0 z-50 overflow-y-auto bg-background text-foreground print-container"
    >
      <input
        ref={sellOutInputRef}
        type="file"
        accept=".csv,.xlsx,.xls"
        hidden
        onChange={(e) => {
          const file = e.target.files?.[0];
          if (file) void handleSellOutFileChange(file);
          e.target.value = '';
        }}
      />
      <input
        ref={benchmarkInputRef}
        type="file"
        accept=".csv,.xlsx,.xls"
        hidden
        onChange={(e) => {
          const file = e.target.files?.[0];
          if (file) void handleBenchmarkUpload(file);
          e.target.value = '';
        }}
      />
      <input
        ref={auditOrderInputRef}
        type="file"
        accept=".csv,.xlsx,.xls"
        hidden
        onChange={(e) => {
          const file = e.target.files?.[0];
          if (file) void handleAuditOrderUpload(file);
          e.target.value = '';
        }}
      />

      <div className="mx-auto max-w-7xl px-6 py-8">
        {/* Header Bar */}
        <header className="flex flex-col gap-5 border-b border-border pb-6 lg:flex-row lg:items-end lg:justify-between">
          <div>
            <p className="eyebrow">
              {t.eyebrowPrefix} · {marketLabel} · {t.eyebrowSuffix}
            </p>
            <div className="mt-2 flex items-center gap-3">
              <Briefcase className="h-6 w-6 shrink-0 text-[#1B2A4A]" />
              <h1 className="font-display text-3xl tracking-tight text-[#1B2A4A] sm:text-4xl">
                {t.title}
              </h1>
            </div>
            <p className="mt-2 max-w-2xl text-sm text-muted-foreground">
              {t.subtitle}
            </p>
          </div>

          <div className="no-print flex flex-wrap items-center gap-2">
            <label className="inline-flex h-8 items-center gap-1.5 border border-[#1B2A4A]/25 bg-card px-2.5 text-xs text-[#1B2A4A]">
              <Globe className="h-3.5 w-3.5 shrink-0 text-[#9E7C38]" />
              <span className="sr-only">{t.languageLabel}</span>
              <select
                aria-label={t.languageLabel}
                value={lang}
                onChange={(e) => handleLangChange(e.target.value as PmLang)}
                className="cursor-pointer bg-transparent pr-1 text-xs font-medium text-[#1B2A4A] focus:outline-none"
              >
                {PM_LANG_OPTIONS.map((opt) => (
                  <option key={opt.value} value={opt.value}>
                    {opt.label}
                  </option>
                ))}
              </select>
            </label>

            <Button
              variant="outline"
              size="sm"
              className="whitespace-nowrap shrink-0 border-[#1B2A4A]/30 text-[#1B2A4A] hover:bg-[#1B2A4A]/5"
              onClick={() => sellOutInputRef.current?.click()}
            >
              <Upload className="h-3.5 w-3.5" />
              {t.importSellOutBtn}
            </Button>

            {activeSellOut && (
              <>
                <Button
                  variant="outline"
                  size="sm"
                  className="whitespace-nowrap shrink-0"
                  onClick={() => {
                    setPendingDataset(activeSellOut);
                    setPendingMap(activeSellOut.mapping);
                    setMapperOpen((v) => !v);
                  }}
                >
                  <SlidersHorizontal className="h-3.5 w-3.5" />
                  {t.mapColsBtn}
                </Button>
                <Button
                  variant="outline"
                  size="sm"
                  className="whitespace-nowrap shrink-0 text-destructive hover:bg-destructive/5"
                  onClick={() => {
                    setActiveSellOut(null);
                    setMapperOpen(false);
                    toast.info(t.sellOutRemovedToast);
                  }}
                >
                  {t.removeSellOutBtn}
                </Button>
              </>
            )}

            <Button
              variant="outline"
              size="sm"
              className="whitespace-nowrap shrink-0"
              onClick={() => {
                toast.info(t.pdfGeneratingToast);
                const scopeUnits = orders.reduce((s, o) => s + o.units, 0);
                const scopeCost = orders.reduce((s, o) => s + o.value, 0);
                const pdfReconciliation = buildOrderReportReconciliation({
                  orderStats,
                  allOrders: allOrders ?? orders,
                  scopeOrders: orders,
                  reportBUnits: scopeUnits,
                  reportBValue: scopeCost,
                  reportCUnits: scopeUnits,
                  reportCValue: scopeCost,
                  reportAUnits: scopeUnits,
                  reportAValue: scopeCost,
                });
                const retailerNames = Array.from(
                  new Set(
                    orders
                      .map((o) => o.retailer?.trim())
                      .filter((r): r is string => Boolean(r && r !== '—')),
                  ),
                ).sort((a, b) => a.localeCompare(b));
                const retailerName =
                  retailerNames.length === 1
                    ? retailerNames[0]
                    : retailerNames.length > 1 && retailerNames.length <= 3
                      ? retailerNames.join(' - ')
                      : retailerNames.length > 3
                        ? `${retailerNames.slice(0, 2).join(' - ')} (+${retailerNames.length - 2})`
                        : '';
                const blueprint = computePmBlueprintReport({
                  orders,
                  refRows,
                  sellOutRows,
                  colorOverrides,
                  orderStats,
                  reconciliation: pdfReconciliation,
                  marketLabel,
                  sellOutFileName: activeSellOut?.fileName ?? null,
                  lang,
                });
                const pdfSizeAnalysis =
                  lang === 'ru'
                    ? analyzeSizeCurve(
                        orders,
                        refRows,
                        effectiveSpecFilter,
                        idealConfig,
                        sellOutRows,
                        'en',
                      )
                    : sizeAnalysis;
                const pdfColorAnalysis =
                  lang === 'ru'
                    ? analyzeColorMatrix(
                        orders,
                        refRows,
                        colorOverrides,
                        sellOutRows,
                        'en',
                      )
                    : colorAnalysis;
                const pdfTopBottomAnalysis =
                  lang === 'ru'
                    ? analyzeTopBottomRatio(
                        orders,
                        refRows,
                        'en',
                        analysis,
                        sellOutRows,
                      )
                    : topBottomAnalysis;
                exportProductManagerPdf({
                  marketLabel,
                  retailerName,
                  orders,
                  refRows,
                  sellOutRows,
                  colorOverrides,
                  blueprint,
                  sizeAnalysis: pdfSizeAnalysis,
                  selectedSpecLabel: activeSpecOption.label,
                  idealConfig,
                  topBottomAnalysis: pdfTopBottomAnalysis,
                  colorAnalysis: pdfColorAnalysis,
                  colorViewMode,
                  colorClassFilter,
                  colorSearch,
                  clusterChartMetric,
                  clusterChartColorMode,
                  selectedColorCluster,
                  sellOutFileName: activeSellOut?.fileName ?? null,
                  lang,
                  reconciliation: pdfReconciliation,
                  orderStats,
                })
                  .then(({filename, reconciliation}) => {
                    if (!reconciliation) return;
                    const uStr = reconciliation.reportBUnits.toLocaleString(numLocale);
                    const vStr = formatEuro(reconciliation.reportBValue);
                    if (reconciliation.exactMatchAll) {
                      toast.success(
                        t.reconciliation.exportSuccessToast(filename, uStr, vStr),
                      );
                    } else if (
                      reconciliation.isMarketFiltered &&
                      reconciliation.exactMatchScopeVsReport
                    ) {
                      toast.warning(
                        t.reconciliation.exportScopeToast(
                          filename,
                          uStr,
                          vStr,
                          reconciliation.attachedUnits.toLocaleString(numLocale),
                          formatEuro(reconciliation.attachedValue),
                        ),
                      );
                    } else {
                      toast.warning(
                        t.reconciliation.exportMismatchToast(filename, uStr, vStr),
                      );
                    }
                  })
                  .catch((err) => {
                    console.error(err);
                    toast.error(t.pdfErrorToast);
                  });
              }}
            >
              <FileDown className="h-3.5 w-3.5" />
              {t.exportPdfBtn}
            </Button>

            <Button
              variant="outline"
              size="sm"
              className="whitespace-nowrap shrink-0"
              onClick={() => {
                toast.info(t.excelGeneratingToast);
                const retailerNames = Array.from(
                  new Set(
                    orders
                      .map((o) => o.retailer?.trim())
                      .filter((r): r is string => Boolean(r && r !== '—')),
                  ),
                ).sort((a, b) => a.localeCompare(b));
                const retailerName =
                  retailerNames.length === 1
                    ? retailerNames[0]
                    : retailerNames.length > 1 && retailerNames.length <= 3
                      ? retailerNames.join(' - ')
                      : retailerNames.length > 3
                        ? `${retailerNames.slice(0, 2).join(' - ')} (+${retailerNames.length - 2})`
                        : '';
                exportRevisedOrderExcel({
                  marketLabel,
                  retailerName,
                  orders,
                  refRows,
                  sellOutRows,
                  colorOverrides,
                  sellOutFileName: activeSellOut?.fileName ?? null,
                  lang,
                  orderStats,
                  reconciliation: liveReconciliation,
                })
                  .then(({filename}) => {
                    toast.success(t.excelSuccessToast(filename));
                  })
                  .catch((err) => {
                    console.error(err);
                    toast.error(t.excelErrorToast);
                  });
              }}
            >
              <FileSpreadsheet className="h-3.5 w-3.5" />
              {t.exportRevisedExcelBtn}
            </Button>

            <Button
              variant="outline"
              size="sm"
              className="whitespace-nowrap shrink-0"
              onClick={() => {
                toast.info(t.printGeneratingToast);
                const pdfLang: PmLang = lang === 'ru' ? 'en' : lang;
                const pdfSizeAnalysis =
                  lang === 'ru'
                    ? analyzeSizeCurve(
                        orders,
                        refRows,
                        effectiveSpecFilter,
                        idealConfig,
                        sellOutRows,
                        'en',
                      )
                    : sizeAnalysis;
                const pdfColorAnalysis =
                  lang === 'ru'
                    ? analyzeColorMatrix(
                        orders,
                        refRows,
                        colorOverrides,
                        sellOutRows,
                        'en',
                      )
                    : colorAnalysis;
                const pdfDepthAnalysis =
                  lang === 'ru'
                    ? analyzeDepthAndAssortment(
                        orders,
                        refRows,
                        analysis,
                        sellOutRows,
                        'en',
                      )
                    : depthAnalysis;
                const pdfTopBottomAnalysis =
                  lang === 'ru'
                    ? analyzeTopBottomRatio(
                        orders,
                        refRows,
                        'en',
                        analysis,
                        sellOutRows,
                      )
                    : topBottomAnalysis;
                const pdfTopBottomFilteredSkus =
                  lang === 'ru'
                    ? pdfTopBottomAnalysis.orderedSkus.filter((item) => {
                        if (
                          tbMacroFilter !== 'all' &&
                          item.macroAnalisi !== tbMacroFilter
                        ) {
                          return false;
                        }
                        const q = tbSkuSearch.trim().toLowerCase();
                        if (!q) return true;
                        return (
                          item.styleName.toLowerCase().includes(q) ||
                          item.styleNumber.toLowerCase().includes(q) ||
                          item.colorName.toLowerCase().includes(q) ||
                          item.sottogruppo.toLowerCase().includes(q)
                        );
                      })
                    : filteredTopBottomSkus;
                const pdfWhatIf =
                  lang === 'ru'
                    ? simulateLongTailReallocation(pdfDepthAnalysis, cutPercent)
                    : whatIf;
                const pdfDepthFilteredSkus =
                  lang === 'ru'
                    ? pdfDepthAnalysis.skus.filter((s) => {
                        if (skuRiskFilter === 'high' && s.risk !== 'high')
                          return false;
                        if (skuRiskFilter === 'medium' && s.risk !== 'medium')
                          return false;
                        if (skuRiskFilter === 'iconic' && !s.isIconic)
                          return false;
                        const q = skuSearch.trim().toLowerCase();
                        if (!q) return true;
                        return (
                          s.styleName.toLowerCase().includes(q) ||
                          s.styleNumber.toLowerCase().includes(q) ||
                          s.colorName.toLowerCase().includes(q) ||
                          s.categoryLabel.toLowerCase().includes(q)
                        );
                      })
                    : filteredSkus;

                exportProductManagerActiveTabPdf({
                  activeTab,
                  marketLabel,
                  lang: pdfLang,
                  sellOutFileName: activeSellOut?.fileName ?? null,
                  sizeAnalysis: pdfSizeAnalysis,
                  selectedSpecLabel: activeSpecOption.label,
                  idealConfig,
                  topBottomAnalysis: pdfTopBottomAnalysis,
                  filteredTopBottomSkus: pdfTopBottomFilteredSkus,
                  tbMacroFilter,
                  tbSkuSearch,
                  colorAnalysis: pdfColorAnalysis,
                  colorViewMode,
                  colorClassFilter,
                  colorSearch,
                  clusterChartMetric,
                  clusterChartColorMode,
                  selectedColorCluster,
                  depthAnalysis: pdfDepthAnalysis,
                  filteredDepthSkus: pdfDepthFilteredSkus,
                  whatIf: pdfWhatIf,
                  cutPercent,
                  skuRiskFilter,
                  skuSearch,
                  auditAnalysis,
                  filteredAuditRows,
                  auditFilterSummary: `${t.secD.filterStore}: ${effectiveAuditStore} · ${t.secD.filterCat}: ${effectiveAuditCat} · ${t.secD.filterScale}: ${effectiveAuditScale} · ${t.secD.filterStatus}: ${auditFilterStatus}`,
                  benchmarkFileName:
                    auditAnalysis.mode === 'standalone'
                      ? 'Stand-Alone Gaussian'
                      : benchmarkState.fileName,
                }).catch((err) => {
                  console.error(err);
                  toast.error(t.printErrorToast);
                });
              }}
            >
              <Printer className="h-3.5 w-3.5" />
              {t.printBtn}
            </Button>

            <Button
              size="sm"
              className="whitespace-nowrap shrink-0 bg-[#1B2A4A] text-[#FBF9F5] hover:bg-[#13203B]"
              onClick={() => onOpenChange(false)}
            >
              <X className="h-3.5 w-3.5" />
              {t.backBtn}
            </Button>
          </div>
        </header>

        {/* Section D Active Notice */}
        {activeSellOut && !mapperOpen && (
          <div className="mt-4 flex flex-wrap items-center justify-between gap-3 border border-emerald-300 bg-emerald-50/50 px-4 py-2.5 text-xs">
            <div className="flex items-center gap-2 text-emerald-900">
              <CheckCircle2 className="h-4 w-4 shrink-0" />
              <span>
                <strong>{t.sellOutActiveTitle}</strong>{' '}
                {t.sellOutActiveDesc(
                  activeSellOut.fileName,
                  sellOutRows.length,
                )}
              </span>
            </div>
            <span className="text-muted-foreground tabular-nums">
              {t.lowCoverageCount(lowCoverageColors.length)}
            </span>
          </div>
        )}

        {/* Section D Column Mapper Panel */}
        {mapperOpen && pendingDataset && pendingMap && (
          <section className="no-print mt-5 border border-border bg-card p-5">
            <div className="flex flex-wrap items-center justify-between gap-3 border-b border-border pb-3">
              <div>
                <p className="eyebrow">{t.mapperEyebrow}</p>
                <h2 className="mt-1 font-display text-xl text-[#1B2A4A]">
                  {pendingDataset.fileName} ({pendingDataset.rows.length}{' '}
                  {t.rowsSuffix})
                </h2>
              </div>
              <div className="flex gap-2">
                <Button
                  variant="outline"
                  size="sm"
                  onClick={() => setMapperOpen(false)}
                >
                  {t.cancel}
                </Button>
                <Button
                  size="sm"
                  className="bg-[#1B2A4A] text-[#FBF9F5] hover:bg-[#13203B]"
                  onClick={applySellOutMapping}
                >
                  {t.applySellOut}
                </Button>
              </div>
            </div>

            <div className="mt-4 grid gap-3 sm:grid-cols-2 md:grid-cols-4 xl:grid-cols-6">
              {(
                [
                  ['category', t.mapperFields.category],
                  ['modelFit', t.mapperFields.modelFit],
                  ['color', t.mapperFields.color],
                  ['size', t.mapperFields.size],
                  ['purchased', t.mapperFields.purchased],
                  ['sold', t.mapperFields.sold],
                  ['soldFullPrice', t.mapperFields.soldFullPrice],
                  ['stock', t.mapperFields.stock],
                  ['retailPrice', t.mapperFields.retailPrice],
                  ['costPrice', t.mapperFields.costPrice],
                  ['store', t.mapperFields.store],
                ] as const
              ).map(([field, label]) => (
                <label key={field} className="block text-xs">
                  <span className="eyebrow block mb-1">{label}</span>
                  <select
                    value={pendingMap[field] ?? ''}
                    onChange={(e) =>
                      setPendingMap((prev) =>
                        prev ? {...prev, [field]: e.target.value} : prev,
                      )
                    }
                    className="h-8 w-full border border-input bg-background px-2 text-xs"
                  >
                    <option value="">{t.unmappedOption}</option>
                    {pendingDataset.headers.map((h) => (
                      <option key={h} value={h}>
                        {h}
                      </option>
                    ))}
                  </select>
                </label>
              ))}
            </div>
            <p className="mt-2.5 text-[11px] text-muted-foreground">
              {t.mapperFullPriceHint}
            </p>
          </section>
        )}

        {/* Top 4 Executive KPI Cards */}
        <section className="mt-6 grid gap-4 sm:grid-cols-2 xl:grid-cols-4">
          <div className="border border-border bg-card p-5">
            <p className="eyebrow">{t.kpiBudgetTitle}</p>
            <p className="mt-2 font-display text-3xl text-[#1B2A4A] tabular-nums">
              {formatEuro(colorAnalysis.totalBudget)}
            </p>
            <p className="mt-1.5 text-xs text-muted-foreground tabular-nums">
              {t.kpiUnitsSkusModels(
                colorAnalysis.totalUnits.toLocaleString(numLocale),
                depthAnalysis.totalSkus,
                depthAnalysis.totalStyles,
              )}
            </p>
          </div>

          <div className="border border-border bg-card p-5">
            <p className="eyebrow">{t.kpiCoreSizeTitle}</p>
            <p className="mt-2 font-display text-3xl text-[#9E7C38] tabular-nums">
              {sizeAnalysis.coreSizeActualPct.toFixed(1)}%
              <span className="ml-2 text-base font-sans text-muted-foreground">
                vs {sizeAnalysis.coreSizeBenchmarkPct.toFixed(1)}%
              </span>
            </p>
            <p className="mt-1.5 text-xs text-muted-foreground tabular-nums">
              {t.kpiBandLabel(
                sizeAnalysis.centralBandActualPct.toFixed(1),
                sizeAnalysis.hasSellOutBenchmark,
              )}
            </p>
          </div>

          <div className="border border-border bg-card p-5">
            <p className="eyebrow">{t.kpiColorTitle}</p>
            <p className="mt-2 font-display text-3xl text-[#1B2A4A] tabular-nums">
              {colorAnalysis.carryOverPct.toFixed(0)}% /{' '}
              {colorAnalysis.fashionPct.toFixed(0)}%
            </p>
            <p className={cn('mt-1.5 text-xs font-medium', trafficColorTone.text)}>
              {colorAnalysis.trafficLight.label}
            </p>
          </div>

          <div className="border border-border bg-card p-5">
            <p className="eyebrow">{t.kpiBrokenTitle}</p>
            <p className="mt-2 font-display text-3xl text-[#B91C1C] tabular-nums">
              {depthAnalysis.highRiskCount}
              <span className="ml-2 text-base font-sans text-muted-foreground">
                {ofWord} {depthAnalysis.totalSkus} SKU
              </span>
            </p>
            <p className="mt-1.5 text-xs text-muted-foreground tabular-nums">
              {t.kpiBrokenSub(
                depthAnalysis.avgDepthGlobal.toFixed(1),
                depthAnalysis.highRiskValueSharePct.toFixed(1),
              )}
            </p>
          </div>
        </section>

        {/* Live Totals Integrity Check: Attached Files vs Exported Report */}
        <section
          aria-label={t.reconciliation.title}
          className={cn(
            'mt-4 border px-4 py-3 text-xs',
            liveReconciliation.exactMatchAll
              ? 'border-emerald-300 bg-emerald-50/50'
              : liveReconciliation.isMarketFiltered &&
                  liveReconciliation.exactMatchScopeVsReport
                ? 'border-amber-300 bg-amber-50/60'
                : 'border-red-300 bg-red-50/60',
          )}
        >
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex flex-wrap items-center gap-2">
              {liveReconciliation.exactMatchAll ? (
                <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-700" />
              ) : (
                <AlertTriangle
                  className={cn(
                    'h-4 w-4 shrink-0',
                    liveReconciliation.isMarketFiltered &&
                      liveReconciliation.exactMatchScopeVsReport
                      ? 'text-amber-700'
                      : 'text-red-700',
                  )}
                />
              )}
              <span className="font-semibold text-[#1B2A4A]">
                {t.reconciliation.title}
              </span>
              <span
                className={cn(
                  'border px-2 py-0.5 text-[10px] font-semibold uppercase tracking-wider',
                  liveReconciliation.exactMatchAll
                    ? 'border-emerald-400 bg-white/80 text-emerald-800'
                    : liveReconciliation.isMarketFiltered &&
                        liveReconciliation.exactMatchScopeVsReport
                      ? 'border-amber-400 bg-white/80 text-amber-800'
                      : 'border-red-400 bg-white/80 text-red-800',
                )}
              >
                {liveReconciliation.exactMatchAll
                  ? t.reconciliation.identicalBadge
                  : liveReconciliation.isMarketFiltered &&
                      liveReconciliation.exactMatchScopeVsReport
                    ? t.reconciliation.scopeIdenticalBadge
                    : t.reconciliation.mismatchBadge}
              </span>
            </div>

            {liveReconciliation.sourceFiles.length > 0 && (
              <button
                type="button"
                onClick={() => setShowReconciliationDetails((v) => !v)}
                className="no-print inline-flex cursor-pointer items-center gap-1 text-[11px] font-medium text-[#1B2A4A] underline underline-offset-2 hover:text-[#9E7C38]"
              >
                {showReconciliationDetails ? (
                  <ChevronDown className="h-3.5 w-3.5" />
                ) : (
                  <ChevronRight className="h-3.5 w-3.5" />
                )}
                {showReconciliationDetails
                  ? t.reconciliation.hideDetails
                  : `${t.reconciliation.showDetails} (${liveReconciliation.sourceFiles.length})`}
              </button>
            )}
          </div>

          <div className="mt-2.5 grid gap-2 sm:grid-cols-2 lg:grid-cols-4 tabular-nums">
            <div className="border border-border/70 bg-white/80 px-3 py-2">
              <p className="text-[10px] uppercase tracking-wider text-muted-foreground">
                {t.reconciliation.attachedLabel(
                  liveReconciliation.attachedFilesCount,
                )}
              </p>
              <p className="mt-0.5 font-semibold text-[#1B2A4A]">
                {liveReconciliation.attachedUnits.toLocaleString(numLocale)}{' '}
                {pcsUnit} · {formatEuroExact(liveReconciliation.attachedValue)}
              </p>
            </div>
            <div className="border border-border/70 bg-white/80 px-3 py-2">
              <p className="text-[10px] uppercase tracking-wider text-muted-foreground">
                {t.reconciliation.reportBLabel}
              </p>
              <p className="mt-0.5 font-semibold text-[#1B2A4A]">
                {liveReconciliation.reportBUnits.toLocaleString(numLocale)}{' '}
                {pcsUnit} · {formatEuro(liveReconciliation.reportBValue)}
              </p>
            </div>
            <div className="border border-border/70 bg-white/80 px-3 py-2">
              <p className="text-[10px] uppercase tracking-wider text-muted-foreground">
                {t.reconciliation.reportALabel}
              </p>
              <p className="mt-0.5 font-semibold text-[#1B2A4A]">
                {(
                  liveReconciliation.reportAUnits +
                  liveReconciliation.reportAExcludedAccessoriesUnits
                ).toLocaleString(numLocale)}{' '}
                {pcsUnit} ·{' '}
                {formatEuro(
                  liveReconciliation.reportAValue +
                    liveReconciliation.reportAExcludedAccessoriesValue,
                )}
              </p>
              {liveReconciliation.reportAExcludedAccessoriesUnits > 0 && (
                <p className="text-[10px] text-muted-foreground">
                  {t.reconciliation.accessoriesNote(
                    liveReconciliation.reportAExcludedAccessoriesUnits.toLocaleString(
                      numLocale,
                    ),
                    formatEuro(
                      liveReconciliation.reportAExcludedAccessoriesValue,
                    ),
                  )}
                </p>
              )}
            </div>
            <div className="border border-border/70 bg-white/80 px-3 py-2">
              <p className="text-[10px] uppercase tracking-wider text-muted-foreground">
                {t.reconciliation.reportCLabel}
              </p>
              <p className="mt-0.5 font-semibold text-[#1B2A4A]">
                {liveReconciliation.reportCUnits.toLocaleString(numLocale)}{' '}
                {pcsUnit} · {formatEuro(liveReconciliation.reportCValue)}
              </p>
            </div>
          </div>

          {liveReconciliation.isMarketFiltered && (
            <p className="mt-2 text-[11px] text-amber-900">
              {t.reconciliation.marketWarning(
                liveReconciliation.attachedUnits.toLocaleString(numLocale),
                formatEuro(liveReconciliation.attachedValue),
                liveReconciliation.scopeOrdersUnits.toLocaleString(numLocale),
                formatEuro(liveReconciliation.scopeOrdersValue),
              )}
            </p>
          )}
          {liveReconciliation.declaredMismatchFiles.length > 0 && (
            <p className="mt-1 text-[11px] text-red-800">
              {t.reconciliation.declaredWarning(
                liveReconciliation.declaredMismatchFiles,
              )}
            </p>
          )}

          {showReconciliationDetails &&
            liveReconciliation.sourceFiles.length > 0 && (
              <div className="mt-3 overflow-x-auto border border-border bg-white">
                <table className="w-full text-xs tabular-nums">
                  <thead>
                    <tr className="border-b border-border bg-[#FBF9F5] text-left text-[11px] text-muted-foreground">
                      <th className="px-3 py-1.5 font-medium">
                        {t.reconciliation.colFile}
                      </th>
                      <th className="px-3 py-1.5 text-right font-medium">
                        {t.reconciliation.colRows}
                      </th>
                      <th className="px-3 py-1.5 text-right font-medium">
                        {t.reconciliation.colUnits}
                      </th>
                      <th className="px-3 py-1.5 text-right font-medium">
                        {t.reconciliation.colValue}
                      </th>
                      <th className="px-3 py-1.5 text-right font-medium">
                        {t.reconciliation.colDeclared}
                      </th>
                      <th className="px-3 py-1.5 text-right font-medium">
                        {t.reconciliation.colStatus}
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {liveReconciliation.sourceFiles.map((sf, idx) => (
                      <tr
                        key={`${sf.fileName}-${idx}`}
                        className="border-b border-border/60"
                      >
                        <td className="px-3 py-1.5 font-medium text-foreground">
                          {sf.fileName}
                        </td>
                        <td className="px-3 py-1.5 text-right">{sf.parsedRows}</td>
                        <td className="px-3 py-1.5 text-right font-medium">
                          {sf.units.toLocaleString(numLocale)}
                        </td>
                        <td className="px-3 py-1.5 text-right font-medium">
                          {formatEuroExact(sf.value)}
                        </td>
                        <td className="px-3 py-1.5 text-right text-muted-foreground">
                          {sf.declaredUnits !== null &&
                          sf.declaredUnits !== undefined
                            ? `${sf.declaredUnits.toLocaleString(numLocale)} ${pcsUnit}${sf.declaredValue !== null && sf.declaredValue !== undefined ? ` · ${formatEuroExact(sf.declaredValue)}` : ''}`
                            : sf.declaredValue !== null &&
                                sf.declaredValue !== undefined
                              ? formatEuroExact(sf.declaredValue)
                              : t.reconciliation.declaredNa}
                        </td>
                        <td
                          className={cn(
                            'px-3 py-1.5 text-right font-medium',
                            sf.declaredMatch === false
                              ? 'text-red-700'
                              : sf.declaredMatch === true
                                ? 'text-emerald-700'
                                : 'text-muted-foreground',
                          )}
                        >
                          {sf.declaredMatch === false
                            ? t.reconciliation.declaredMismatch
                            : sf.declaredMatch === true
                              ? t.reconciliation.declaredOk
                              : 'OK'}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                  <tfoot>
                    <tr className="border-t-2 border-[#B68D4C] bg-[#EDE3D2] font-semibold text-[#1B2A4A]">
                      <td className="px-3 py-2">
                        {t.reconciliation.totalRow} (
                        {liveReconciliation.sourceFiles.length})
                      </td>
                      <td className="px-3 py-2 text-right">
                        {liveReconciliation.sourceFiles.reduce(
                          (s, sf) => s + sf.parsedRows,
                          0,
                        )}
                      </td>
                      <td className="px-3 py-2 text-right">
                        {liveReconciliation.attachedUnits.toLocaleString(
                          numLocale,
                        )}
                      </td>
                      <td className="px-3 py-2 text-right">
                        {formatEuroExact(liveReconciliation.attachedValue)}
                      </td>
                      <td className="px-3 py-2 text-right" />
                      <td className="px-3 py-2 text-right">100%</td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            )}
        </section>

        {/* Tab Navigation */}
        <nav
          aria-label={t.modalAria}
          className="no-print mt-7 flex flex-wrap gap-2 border-b border-border pb-3"
        >
          {(
            [
              {
                id: 'sizes',
                label: t.tabs.sizes,
                Icon: Ruler,
              },
              {
                id: 'topBottom',
                label: t.tabs.topBottom,
                Icon: Scale,
              },
              {
                id: 'colors',
                label: t.tabs.colors,
                Icon: Palette,
              },
              {
                id: 'depth',
                label: t.tabs.depth,
                Icon: Layers,
              },
              {
                id: 'audit',
                label: t.tabs.audit,
                Icon: ClipboardCheck,
              },
            ] as const
          ).map(({id, label, Icon}) => {
            const active = activeTab === id;
            return (
              <button
                key={id}
                type="button"
                onClick={() => setActiveTab(id)}
                className={cn(
                  'inline-flex items-center gap-2 whitespace-nowrap shrink-0 cursor-pointer border px-4 py-2 text-xs font-medium tracking-wider uppercase transition-colors',
                  active
                    ? 'border-[#1B2A4A] bg-[#1B2A4A] text-[#FBF9F5]'
                    : 'border-border bg-card text-foreground hover:border-[#B68D4C]',
                )}
              >
                <Icon className="h-3.5 w-3.5" />
                {label}
              </button>
            );
          })}
        </nav>

        {/* ===================== SEZIONE A: CURVA TAGLIE ===================== */}
        {activeTab === 'sizes' && (
          <section className="mt-6 space-y-6">
            {/* Curva Ideale Lusso Extra-Fine + Specifiche Filter & Calibration Sliders */}
            <div className="border border-border bg-card p-5">
              <div className="flex flex-wrap items-center justify-between gap-2 border-b border-border/70 pb-3">
                <div>
                  <p className="eyebrow">{t.secA.idealTitle}</p>
                  <p className="mt-0.5 text-xs text-muted-foreground">
                    {t.secA.idealDesc}
                  </p>
                </div>
                <div className="flex flex-wrap items-center gap-4">
                  <span className="text-xs text-muted-foreground">
                    {sizeAnalysis.hasExplicitSizeData
                      ? t.secA.sourceExplicit
                      : t.secA.sourceEstimated}
                  </span>
                  <button
                    type="button"
                    onClick={() => {
                      setSpecFilter('all');
                      setIdealConfig({
                        preset: 'all',
                        centralBoost: 0,
                        tailTrim: 0,
                      });
                    }}
                    className="inline-flex cursor-pointer items-center gap-1 text-xs text-muted-foreground hover:text-foreground"
                  >
                    <RotateCcw className="h-3 w-3" />
                    {t.secA.reset}
                  </button>
                </div>
              </div>

              <div className="mt-4 grid gap-6 lg:grid-cols-12 lg:items-start">
                <div className="lg:col-span-8">
                  <div className="flex flex-wrap gap-1.5">
                    {specOptions.map((spec) => {
                      const active = effectiveSpecFilter === spec.id;
                      return (
                        <button
                          key={spec.id}
                          type="button"
                          title={`${spec.label} · ${spec.units.toLocaleString(numLocale)} ${pcsUnit}`}
                          onClick={() => {
                            setSpecFilter(spec.id);
                            setIdealConfig((prev) => ({
                              ...prev,
                              preset: spec.preset,
                            }));
                          }}
                          className={cn(
                            'cursor-pointer whitespace-nowrap border px-3 py-1.5 text-xs transition-colors',
                            active
                              ? 'border-[#1B2A4A] bg-[#1B2A4A] text-[#FBF9F5]'
                              : 'border-border bg-background hover:border-[#B68D4C]',
                          )}
                        >
                          {spec.label}
                          {spec.id !== 'all' && spec.units > 0 && (
                            <span
                              className={cn(
                                'ml-1.5 tabular-nums',
                                active
                                  ? 'text-[#FBF9F5]/75'
                                  : 'text-muted-foreground',
                              )}
                            >
                              ({spec.units})
                            </span>
                          )}
                        </button>
                      );
                    })}
                  </div>

                  <p className="mt-3 text-xs text-muted-foreground">
                    {t.secA.scaleNote}
                  </p>
                </div>

                <div className="space-y-3 border-t border-border/70 pt-4 lg:col-span-4 lg:border-t-0 lg:border-l lg:pl-5 lg:pt-0">
                  <div>
                    <div className="flex justify-between text-xs">
                      <span>{t.secA.centralSlider}</span>
                      <span className="font-medium tabular-nums">
                        {idealConfig.centralBoost >= 0 ? '+' : ''}
                        {idealConfig.centralBoost} pt
                      </span>
                    </div>
                    <input
                      type="range"
                      min={-8}
                      max={12}
                      step={1}
                      value={idealConfig.centralBoost}
                      onChange={(e) =>
                        setIdealConfig((prev) => ({
                          ...prev,
                          centralBoost: Number(e.target.value),
                        }))
                      }
                      className="mt-1 w-full accent-[#1B2A4A]"
                    />
                  </div>

                  <div>
                    <div className="flex justify-between text-xs">
                      <span>{t.secA.wingsSlider}</span>
                      <span className="font-medium tabular-nums">
                        {idealConfig.tailTrim >= 0 ? '-' : '+'}
                        {Math.abs(idealConfig.tailTrim)} pt
                      </span>
                    </div>
                    <input
                      type="range"
                      min={-4}
                      max={6}
                      step={1}
                      value={idealConfig.tailTrim}
                      onChange={(e) =>
                        setIdealConfig((prev) => ({
                          ...prev,
                          tailTrim: Number(e.target.value),
                        }))
                      }
                      className="mt-1 w-full accent-[#B68D4C]"
                    />
                  </div>
                </div>
              </div>
            </div>

            {/* Chart + Automatic Alerts */}
            <div className="grid gap-6 lg:grid-cols-12">
              <div className="border border-border bg-card p-5 lg:col-span-8">
                <div className="mb-4 flex flex-wrap items-baseline justify-between gap-2">
                  <div>
                    <h2 className="font-display text-2xl text-[#1B2A4A]">
                      {t.secA.chartTitle}
                    </h2>
                    <p className="text-xs text-muted-foreground">
                      {t.secA.specPrefix}{' '}
                      <span className="font-medium text-foreground">
                        {activeSpecOption.label}
                      </span>{' '}
                      · {t.secA.scaleCompact}
                    </p>
                  </div>
                  <p className="text-xs font-medium text-muted-foreground tabular-nums">
                    {sizeAnalysis.totalUnits.toLocaleString(numLocale)}{' '}
                    {pcsUnit} · {formatEuro(sizeAnalysis.totalValue)}
                  </p>
                </div>

                <div className="h-[340px] w-full">
                  <ResponsiveContainer width="100%" height={340}>
                    <ComposedChart
                      data={sizeAnalysis.points}
                      margin={{top: 10, right: 16, left: -12, bottom: 5}}
                    >
                      <CartesianGrid strokeDasharray="3 3" stroke="#E5DDD0" />
                      <XAxis
                        dataKey="sizeLabel"
                        interval={0}
                        tick={{fontSize: 11, fill: CHARCOAL}}
                      />
                      <YAxis
                        tickFormatter={(v) => `${v}%`}
                        tick={{fontSize: 11, fill: CHARCOAL}}
                      />
                      <Tooltip
                        formatter={(value: unknown, name: unknown) => [
                          `${Number(value ?? 0).toFixed(1)}%`,
                          String(name ?? ''),
                        ]}
                        labelFormatter={(label) =>
                          t.secA.tooltipSize(String(label ?? ''))
                        }
                        contentStyle={{
                          backgroundColor: '#FDFCF9',
                          border: '1px solid #D9CFC0',
                          fontSize: '12px',
                        }}
                      />
                      <Legend wrapperStyle={{fontSize: '12px'}} />
                      <Bar
                        dataKey="actualPct"
                        name={t.secA.seriesActual}
                        fill={NAVY}
                        barSize={30}
                        radius={[2, 2, 0, 0]}
                      />
                      <Line
                        type="monotone"
                        dataKey="idealPct"
                        name={t.secA.seriesIdeal}
                        stroke={CAMEL}
                        strokeWidth={2.5}
                        dot={{r: 4, fill: CAMEL}}
                      />
                      {sizeAnalysis.hasSellOutBenchmark && (
                        <Line
                          type="monotone"
                          dataKey="sellOutPct"
                          name={t.secA.seriesSellOut}
                          stroke={SAGE}
                          strokeWidth={2.5}
                          strokeDasharray="5 3"
                          dot={{r: 4, fill: SAGE}}
                        />
                      )}
                    </ComposedChart>
                  </ResponsiveContainer>
                </div>
              </div>

              <div className="space-y-4 lg:col-span-4">
                <div className="border border-border bg-card p-5">
                  <p className="eyebrow">{t.secA.alertsTitle}</p>
                  <div className="mt-3 space-y-3">
                    {sizeAnalysis.alerts.map((al, i) => {
                      const cls =
                        al.severity === 'critical'
                          ? 'border-red-300 bg-red-50/70 text-red-900'
                          : al.severity === 'warning'
                            ? 'border-amber-300 bg-amber-50/70 text-amber-900'
                            : 'border-emerald-300 bg-emerald-50/60 text-emerald-900';
                      const label =
                        al.severity === 'critical'
                          ? t.secA.sevCritical
                          : al.severity === 'warning'
                            ? t.secA.sevWarning
                            : t.secA.sevOk;
                      return (
                        <div key={i} className={cn('border p-3 text-xs', cls)}>
                          <div className="flex items-start gap-2">
                            {al.severity === 'ok' ? (
                              <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0" />
                            ) : (
                              <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0" />
                            )}
                            <div>
                              <p className="font-semibold tracking-wide">
                                {label} · {al.title}
                              </p>
                              <p className="mt-1 opacity-90">{al.detail}</p>
                            </div>
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>
              </div>
            </div>

            {/* Numeric Per-Size Breakdown */}
            <div className="border border-border bg-card p-5 overflow-x-auto">
              <p className="eyebrow">{t.secA.tableEyebrow}</p>
              <table className="mt-3 w-full text-xs">
                <thead>
                  <tr className="border-b border-border text-left text-muted-foreground">
                    <th className="py-2 pr-4 font-medium">{t.secA.colSize}</th>
                    <th className="py-2 px-3 text-right font-medium">
                      {t.secA.colUnits}
                    </th>
                    <th className="py-2 px-3 text-right font-medium">
                      {t.secA.colActualPct}
                    </th>
                    <th className="py-2 px-3 text-right font-medium">
                      {t.secA.colIdealPct}
                    </th>
                    {sizeAnalysis.hasSellOutBenchmark && (
                      <th className="py-2 px-3 text-right font-medium">
                        {t.secA.colSellOutPct}
                      </th>
                    )}
                    <th className="py-2 pl-3 text-right font-medium">
                      {t.secA.colDelta}
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {sizeAnalysis.points.map((pt) => {
                    const isCore = pt.size === '46';
                    const lowDelta = pt.deltaPct <= -2;
                    return (
                      <tr
                        key={pt.size}
                        className={cn(
                          'border-b border-border/60 last:border-0',
                          isCore && 'bg-[#FAF5EB]',
                        )}
                      >
                        <td className="py-2 pr-4 font-semibold text-[#1B2A4A] tabular-nums">
                          {t.secA.sizeRowPrefix} {pt.sizeLabel}
                          {isCore ? ` · ${t.secA.sizeCoreBadge}` : ''}
                        </td>
                        <td className="py-2 px-3 text-right tabular-nums">
                          {pt.actualUnits.toLocaleString(numLocale)}
                        </td>
                        <td className="py-2 px-3 text-right font-medium tabular-nums">
                          {pt.actualPct.toFixed(1)}%
                        </td>
                        <td className="py-2 px-3 text-right text-muted-foreground tabular-nums">
                          {pt.idealPct.toFixed(1)}%
                        </td>
                        {sizeAnalysis.hasSellOutBenchmark && (
                          <td className="py-2 px-3 text-right font-medium text-emerald-800 tabular-nums">
                            {pt.sellOutPct !== null
                              ? `${pt.sellOutPct.toFixed(1)}%`
                              : '—'}
                          </td>
                        )}
                        <td
                          className={cn(
                            'py-2 pl-3 text-right font-medium tabular-nums',
                            lowDelta
                              ? 'text-[#B91C1C]'
                              : pt.deltaPct >= 2
                                ? 'text-amber-800'
                                : 'text-emerald-800',
                          )}
                        >
                          {pt.deltaPct > 0 ? '+' : ''}
                          {pt.deltaPct.toFixed(1)} pt
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
                {sizeAnalysis.points.length > 0 && (() => {
                  const sumActualPct = sizeAnalysis.points.reduce(
                    (s, p) => s + p.actualPct,
                    0,
                  );
                  const sumIdealPct = sizeAnalysis.points.reduce(
                    (s, p) => s + p.idealPct,
                    0,
                  );
                  const sumSellOutPct = sizeAnalysis.hasSellOutBenchmark
                    ? sizeAnalysis.points.reduce(
                        (s, p) => s + (p.sellOutPct ?? 0),
                        0,
                      )
                    : null;
                  const sumBenchPct = sizeAnalysis.points.reduce(
                    (s, p) => s + p.activeBenchmarkPct,
                    0,
                  );
                  const netDeltaPct = Number(
                    (sumActualPct - sumBenchPct).toFixed(1),
                  );
                  return (
                    <tfoot>
                      <tr className="border-t-2 border-[#B68D4C] bg-[#EDE3D2] font-semibold text-[#1B2A4A] tabular-nums">
                        <td className="py-2.5 pr-4">
                          {lang === 'en' ? 'TOTAL' : lang === 'ru' ? 'ИТОГО' : 'TOTALE'}
                        </td>
                        <td className="py-2.5 px-3 text-right">
                          {sizeAnalysis.totalUnits.toLocaleString(numLocale)}
                        </td>
                        <td className="py-2.5 px-3 text-right">
                          {sumActualPct.toFixed(1)}%
                        </td>
                        <td className="py-2.5 px-3 text-right">
                          {sumIdealPct.toFixed(1)}%
                        </td>
                        {sizeAnalysis.hasSellOutBenchmark && (
                          <td className="py-2.5 px-3 text-right text-emerald-800">
                            {sumSellOutPct !== null
                              ? `${sumSellOutPct.toFixed(1)}%`
                              : '—'}
                          </td>
                        )}
                        <td className="py-2.5 pl-3 text-right">
                          {netDeltaPct > 0 ? '+' : ''}
                          {netDeltaPct.toFixed(1)} pt
                        </td>
                      </tr>
                    </tfoot>
                  );
                })()}
              </table>
            </div>
          </section>
        )}

        {/* ===================== SEZIONE B: RAPPORTO TOP / BOTTOM ===================== */}
        {activeTab === 'topBottom' && (
          <section className="mt-6 space-y-6">
            {/* Merchandiser Status Banner */}
            {(() => {
              const tbTone =
                topBottomAnalysis.status === 'optimal'
                  ? {
                      dotBg: 'bg-emerald-700',
                      text: 'text-emerald-800',
                      boxBg: 'bg-emerald-50/60 border-emerald-300',
                      ratioText: 'text-emerald-800',
                    }
                  : topBottomAnalysis.status === 'missing'
                    ? {
                        dotBg: 'bg-red-700',
                        text: 'text-red-800',
                        boxBg: 'bg-red-50/70 border-red-300',
                        ratioText: 'text-[#B91C1C]',
                      }
                    : {
                        dotBg: 'bg-amber-600',
                        text: 'text-amber-900',
                        boxBg: 'bg-amber-50/70 border-amber-300',
                        ratioText: 'text-amber-800',
                      };
              const ratioFormatted =
                topBottomAnalysis.orderTopBottomSkuRatio !== null
                  ? topBottomAnalysis.orderTopBottomSkuRatio.toFixed(2)
                  : t.secTB.ratioNotAvail;
              const topCov =
                topBottomAnalysis.catalogTopSkus > 0
                  ? (
                      (topBottomAnalysis.orderTopSkus /
                        topBottomAnalysis.catalogTopSkus) *
                      100
                    ).toFixed(1)
                  : '0.0';
              const bottomCov =
                topBottomAnalysis.catalogBottomSkus > 0
                  ? (
                      (topBottomAnalysis.orderBottomSkus /
                        topBottomAnalysis.catalogBottomSkus) *
                      100
                    ).toFixed(1)
                  : '0.0';
              const deltaDisplay =
                topBottomAnalysis.deltaRatio !== null
                  ? `${topBottomAnalysis.deltaRatio >= 0 ? '+' : ''}${topBottomAnalysis.deltaRatio.toFixed(2)}`
                  : t.secTB.ratioNotAvail;
              const unitsRatioStr =
                topBottomAnalysis.unitsRatio !== null
                  ? topBottomAnalysis.unitsRatio.toFixed(2)
                  : t.secTB.ratioNotAvail;
              const valueRatioStr =
                topBottomAnalysis.valueRatio !== null
                  ? topBottomAnalysis.valueRatio.toFixed(2)
                  : t.secTB.ratioNotAvail;

              const calc = topBottomAnalysis.rebalanceCalc;
              const rebalanceHeadline =
                topBottomAnalysis.status === 'optimal'
                  ? 'OK · 1.57'
                  : calc.addTarget === 'BOTTOM'
                    ? `+${calc.ceilAdd} BOTTOM`
                    : calc.addTarget === 'TOP'
                      ? `+${calc.ceilAdd} TOP`
                      : t.secTB.ratioNotAvail;

              const sideUnitLabel =
                calc.addTarget === 'BOTTOM' ? 'BOTTOM' : 'TOP';
              const calcFormulaExpr =
                calc.addTarget === 'BOTTOM'
                  ? `⌈ (${topBottomAnalysis.orderTopSkus} / 1.57) − ${topBottomAnalysis.orderBottomSkus} ⌉ = ${calc.exactTargetCount.toFixed(2)} − ${topBottomAnalysis.orderBottomSkus}`
                  : `⌈ (${topBottomAnalysis.orderBottomSkus} × 1.57) − ${topBottomAnalysis.orderTopSkus} ⌉ = ${calc.exactTargetCount.toFixed(2)} − ${topBottomAnalysis.orderTopSkus}`;
              const ceilDeltaStr =
                calc.ceilDeltaFromTarget !== null
                  ? `${calc.ceilDeltaFromTarget >= 0 ? '+' : ''}${calc.ceilDeltaFromTarget.toFixed(2)}`
                  : '0.00';
              const roundDeltaStr =
                calc.roundDeltaFromTarget !== null
                  ? `${calc.roundDeltaFromTarget >= 0 ? '+' : ''}${calc.roundDeltaFromTarget.toFixed(2)}`
                  : '0.00';
              const showRoundAlternative =
                calc.roundAdd > 0 &&
                calc.roundAdd !== calc.ceilAdd &&
                calc.roundNewRatio !== null;

              return (
                <>
                  <div
                    className={cn(
                      'flex flex-col gap-4 border p-5',
                      tbTone.boxBg,
                    )}
                  >
                    <div className="flex flex-col gap-4 sm:flex-row sm:items-start sm:justify-between">
                      <div className="flex items-start gap-3">
                        <span
                          aria-hidden="true"
                          className={cn(
                            'mt-1 h-3.5 w-3.5 shrink-0 rounded-full',
                            tbTone.dotBg,
                          )}
                        />
                        <div>
                          <p className={cn('text-sm font-semibold', tbTone.text)}>
                            {t.secTB.bannerPrefix} {topBottomAnalysis.statusBadge}
                          </p>
                          <p className="mt-1 text-xs font-medium text-foreground">
                            {topBottomAnalysis.diagnosisTitle}
                          </p>
                          <p className="mt-0.5 text-xs text-foreground/80">
                            {topBottomAnalysis.diagnosisDetail}
                          </p>
                        </div>
                      </div>

                      <div className="flex shrink-0 gap-6 text-right tabular-nums">
                        <div>
                          <p className="eyebrow">ORDER RATIO</p>
                          <p
                            className={cn(
                              'font-display text-2xl',
                              tbTone.ratioText,
                            )}
                          >
                            {ratioFormatted}
                          </p>
                          <p className="text-[11px] text-muted-foreground">
                            {topBottomAnalysis.orderTopSkus} /{' '}
                            {topBottomAnalysis.orderBottomSkus} SKU
                          </p>
                        </div>
                        <div>
                          <p className="eyebrow">TARGET</p>
                          <p className="font-display text-2xl text-[#1B2A4A]">
                            {topBottomAnalysis.targetRatioDisplay.toFixed(2)}
                          </p>
                        </div>
                      </div>
                    </div>

                    {calc.addTarget !== 'NONE' && calc.isOutsideCorridor && (
                      <div className="border border-amber-300/80 bg-[#FDFCF9]/95 p-4 text-xs tabular-nums">
                        <div className="flex flex-wrap items-baseline justify-between gap-2">
                          <p className="eyebrow text-[#9E7C38]">
                            {t.secTB.calcEyebrow}
                          </p>
                          <p className="font-medium text-[#1B2A4A]">
                            {calc.addTarget === 'BOTTOM'
                              ? t.secTB.calcAddSideBottom
                              : t.secTB.calcAddSideTop}
                          </p>
                        </div>

                        <p className="mt-1.5 font-mono text-[11px] text-[#1B2A4A]/90">
                          {t.secTB.calcExactStep(
                            calcFormulaExpr,
                            calc.xExact.toFixed(2),
                            sideUnitLabel,
                          )}
                        </p>

                        <div
                          className={cn(
                            'mt-3 grid gap-3',
                            showRoundAlternative
                              ? 'sm:grid-cols-2'
                              : 'sm:grid-cols-1',
                          )}
                        >
                          <div className="border border-[#B68D4C]/60 bg-[#FAF5EB] p-3">
                            <div className="flex items-center justify-between gap-2">
                              <span className="font-semibold text-[#1B2A4A]">
                                {t.secTB.calcCeilOption}
                              </span>
                              <span className="font-display text-base font-semibold text-[#9E7C38]">
                                {t.secTB.calcAddBadge(calc.ceilAdd, sideUnitLabel)}
                              </span>
                            </div>
                            <div className="mt-1.5 flex flex-wrap gap-x-4 gap-y-1 text-[11px] text-foreground/85">
                              <span>
                                {t.secTB.calcNewTotalLabel(
                                  calc.ceilNewTotal,
                                  sideUnitLabel,
                                )}
                              </span>
                              <span className="font-semibold text-[#1B2A4A]">
                                {t.secTB.calcNewRatioLabel(
                                  calc.ceilNewRatio !== null
                                    ? calc.ceilNewRatio.toFixed(2)
                                    : t.secTB.ratioNotAvail,
                                )}
                              </span>
                              <span className="font-medium text-emerald-800">
                                {t.secTB.calcOutcomeReached(ceilDeltaStr)}
                              </span>
                            </div>
                          </div>

                          {showRoundAlternative && (
                            <div className="border border-border bg-card p-3">
                              <div className="flex items-center justify-between gap-2">
                                <span className="font-medium text-foreground">
                                  {t.secTB.calcRoundOption}
                                </span>
                                <span className="font-display text-base text-[#1B2A4A]">
                                  {t.secTB.calcAddBadge(
                                    calc.roundAdd,
                                    sideUnitLabel,
                                  )}
                                </span>
                              </div>
                              <div className="mt-1.5 flex flex-wrap gap-x-4 gap-y-1 text-[11px] text-muted-foreground">
                                <span>
                                  {t.secTB.calcNewTotalLabel(
                                    calc.roundNewTotal,
                                    sideUnitLabel,
                                  )}
                                </span>
                                <span className="font-semibold text-[#1B2A4A]">
                                  {t.secTB.calcNewRatioLabel(
                                    calc.roundNewRatio !== null
                                      ? calc.roundNewRatio.toFixed(2)
                                      : t.secTB.ratioNotAvail,
                                  )}
                                </span>
                                <span>
                                  {t.secTB.calcOutcomeClose(roundDeltaStr)}
                                </span>
                              </div>
                            </div>
                          )}
                        </div>
                      </div>
                    )}

                    {calc.addTarget !== 'NONE' && !calc.isOutsideCorridor && (
                      <div className="border-t border-emerald-200/90 pt-2.5 text-[11px] text-emerald-950/85 tabular-nums flex flex-wrap items-center justify-between gap-2">
                        <span className="font-mono">
                          {t.secTB.calcExactStep(
                            calcFormulaExpr,
                            calc.xExact.toFixed(2),
                            sideUnitLabel,
                          )}
                        </span>
                        <span>
                          {t.secTB.calcOptionalNote(
                            calc.ceilAdd,
                            sideUnitLabel,
                            calc.ceilNewTotal,
                            calc.ceilNewRatio !== null
                              ? calc.ceilNewRatio.toFixed(2)
                              : t.secTB.ratioNotAvail,
                          )}
                        </span>
                      </div>
                    )}
                  </div>

                  {/* 4-Card KPI Strip */}
                  <div className="grid gap-4 sm:grid-cols-2 xl:grid-cols-4">
                    <div className="border border-border bg-card p-5">
                      <p className="eyebrow">{t.secTB.kpiRatioTitle}</p>
                      <p className="mt-2 font-display text-3xl text-[#1B2A4A] tabular-nums">
                        {ratioFormatted}
                        <span className="ml-2 text-base font-sans text-muted-foreground">
                          vs {topBottomAnalysis.targetRatioDisplay.toFixed(2)}
                        </span>
                      </p>
                      <p className="mt-1.5 text-xs text-muted-foreground tabular-nums">
                        {t.secTB.kpiRatioTargetSub(
                          topBottomAnalysis.targetRatioDisplay.toFixed(2),
                          deltaDisplay,
                        )}
                      </p>
                    </div>

                    <div className="border border-border bg-card p-5">
                      <p className="eyebrow">{t.secTB.kpiTopSkusTitle}</p>
                      <p className="mt-2 font-display text-3xl text-[#1B2A4A] tabular-nums">
                        {topBottomAnalysis.orderTopSkus}
                        <span className="ml-2 text-base font-sans text-muted-foreground">
                          SKU
                        </span>
                      </p>
                      <p className="mt-1.5 text-xs text-muted-foreground tabular-nums">
                        {t.secTB.kpiCatalogSub(
                          topBottomAnalysis.catalogTopSkus,
                          topCov,
                          topBottomAnalysis.topStylesCount,
                        )}
                      </p>
                    </div>

                    <div className="border border-border bg-card p-5">
                      <p className="eyebrow">{t.secTB.kpiBottomSkusTitle}</p>
                      <p className="mt-2 font-display text-3xl text-[#9E7C38] tabular-nums">
                        {topBottomAnalysis.orderBottomSkus}
                        <span className="ml-2 text-base font-sans text-muted-foreground">
                          SKU
                        </span>
                      </p>
                      <p className="mt-1.5 text-xs text-muted-foreground tabular-nums">
                        {t.secTB.kpiCatalogSub(
                          topBottomAnalysis.catalogBottomSkus,
                          bottomCov,
                          topBottomAnalysis.bottomStylesCount,
                        )}
                      </p>
                    </div>

                    <div className="border border-border bg-card p-5">
                      <p className="eyebrow">{t.secTB.kpiRebalanceTitle}</p>
                      <p
                        className={cn(
                          'mt-2 font-display text-2xl tabular-nums',
                          topBottomAnalysis.status === 'optimal'
                            ? 'text-emerald-800'
                            : 'text-[#B45309]',
                        )}
                      >
                        {rebalanceHeadline}
                      </p>
                      <p className="mt-2 text-xs text-muted-foreground tabular-nums">
                        {t.secTB.kpiUnitsRatioSub(unitsRatioStr, valueRatioStr)}
                      </p>
                    </div>
                  </div>

                  {/* Chart + Rebalance Calculator */}
                  <div className="grid gap-6 lg:grid-cols-12">
                    <div className="border border-border bg-card p-5 lg:col-span-7">
                      <div className="mb-4 flex flex-wrap items-baseline justify-between gap-2">
                        <div>
                          <h2 className="font-display text-2xl text-[#1B2A4A]">
                            {t.secTB.chartTitle}
                          </h2>
                          <p className="text-xs text-muted-foreground">
                            {t.secTB.chartSub}
                          </p>
                        </div>
                        <p className="text-xs font-medium text-muted-foreground tabular-nums">
                          {topBottomAnalysis.totalOrderedSkus} SKU
                          {topBottomAnalysis.hasSellOutData
                            ? ` · Sell-Out PP ${topBottomAnalysis.totalSellOutFullPricePct.toFixed(1)}%`
                            : ''}
                        </p>
                      </div>

                      {!topBottomAnalysis.hasSellOutData && (
                        <div className="mb-3 border border-amber-300 bg-amber-50/70 px-3 py-2 text-[11px] text-amber-900">
                          {t.secTB.sellOutMissingHint}
                        </div>
                      )}

                      <div className="h-[310px] w-full">
                        <ResponsiveContainer width="100%" height={310}>
                          <BarChart
                            data={topBottomAnalysis.macroBreakdown}
                            margin={{top: 10, right: 16, left: -12, bottom: 5}}
                          >
                            <CartesianGrid
                              strokeDasharray="3 3"
                              stroke="#E5DDD0"
                            />
                            <XAxis
                              dataKey="label"
                              interval={0}
                              tick={{fontSize: 10, fill: CHARCOAL}}
                            />
                            <YAxis
                              tickFormatter={(v) => `${v}%`}
                              tick={{fontSize: 11, fill: CHARCOAL}}
                            />
                            <Tooltip
                              content={({active, payload}) => {
                                if (!active || !payload || payload.length === 0) {
                                  return null;
                                }
                                const item = payload[0].payload as (typeof topBottomAnalysis.macroBreakdown)[number];
                                return (
                                  <div className="border border-[#D9CFC0] bg-[#FDFCF9] p-3 text-xs shadow-sm tabular-nums">
                                    <p className="font-semibold text-[#1B2A4A]">
                                      {item.label}
                                    </p>
                                    <p className="mt-1 text-[#1B2A4A]">
                                      {t.secTB.seriesOrderPct}:{' '}
                                      <strong>{item.orderSkuPct.toFixed(1)}%</strong> ({item.orderSkus} SKU)
                                    </p>
                                    <p className="mt-0.5 text-[#4A6741]">
                                      {t.secTB.seriesSellOutFullPricePct}:{' '}
                                      {item.sellOutPurchased > 0 ? (
                                        <strong>
                                          {item.sellOutFullPricePct.toFixed(1)}% ({item.sellOutFullPriceSold}/{item.sellOutPurchased} {pcsUnit})
                                        </strong>
                                      ) : (
                                        <span>—</span>
                                      )}
                                    </p>
                                  </div>
                                );
                              }}
                            />
                            <Legend wrapperStyle={{fontSize: '12px'}} />
                            <Bar
                              dataKey="orderSkuPct"
                              name={t.secTB.seriesOrderPct}
                              fill={NAVY}
                              barSize={24}
                              radius={[2, 2, 0, 0]}
                            />
                            <Bar
                              dataKey="sellOutFullPricePct"
                              name={t.secTB.seriesSellOutFullPricePct}
                              fill={SAGE}
                              barSize={24}
                              radius={[2, 2, 0, 0]}
                            />
                          </BarChart>
                        </ResponsiveContainer>
                      </div>

                      <div className="mt-3 flex flex-wrap items-center justify-between gap-2 border-t-2 border-[#B68D4C] bg-[#EDE3D2] px-3.5 py-2 text-xs font-semibold text-[#1B2A4A] tabular-nums">
                        <span>{lang === 'en' ? 'TOTAL' : 'TOTALE'}</span>
                        <span>
                          {t.secTB.seriesOrderPct}: 100.0% ({topBottomAnalysis.totalOrderedSkus} SKU) ·{' '}
                          {t.secTB.seriesSellOutFullPricePct}:{' '}
                          {topBottomAnalysis.hasSellOutData
                            ? `${topBottomAnalysis.totalSellOutFullPricePct.toFixed(1)}% (${topBottomAnalysis.totalSellOutFullPriceSold.toLocaleString(numLocale)}/${topBottomAnalysis.totalSellOutPurchased.toLocaleString(numLocale)} ${pcsUnit})`
                            : '—'}
                        </span>
                      </div>
                    </div>

                    <div className="border border-border bg-card p-5 lg:col-span-5 flex flex-col justify-between gap-4">
                      <div>
                        <p className="eyebrow">{t.secTB.rebalancePanelTitle}</p>
                        <p className="mt-1 text-xs text-muted-foreground">
                          {t.secTB.rebalancePanelSub(
                            topBottomAnalysis.targetRatioDisplay.toFixed(2),
                          )}
                        </p>

                        <div className="mt-4 divide-y divide-border/70 border border-border text-xs tabular-nums">
                          <div className="flex items-center justify-between px-3.5 py-2.5 bg-[#FAF5EB]/70">
                            <span className="font-semibold text-[#1B2A4A]">
                              {t.secTB.metricSkuLabel}
                            </span>
                            <span className="font-semibold text-[#1B2A4A]">
                              {topBottomAnalysis.orderTopSkus} /{' '}
                              {topBottomAnalysis.orderBottomSkus} ={' '}
                              {ratioFormatted}
                            </span>
                          </div>
                          <div className="flex items-center justify-between px-3.5 py-2">
                            <span className="text-muted-foreground">
                              {t.secTB.metricStyleLabel}
                            </span>
                            <span className="font-medium">
                              {topBottomAnalysis.topStylesCount} /{' '}
                              {topBottomAnalysis.bottomStylesCount} ={' '}
                              {topBottomAnalysis.styleRatio !== null
                                ? topBottomAnalysis.styleRatio.toFixed(2)
                                : t.secTB.ratioNotAvail}
                            </span>
                          </div>
                          <div className="flex items-center justify-between px-3.5 py-2">
                            <span className="text-muted-foreground">
                              {t.secTB.metricUnitsLabel}
                            </span>
                            <span className="font-medium">
                              {topBottomAnalysis.topUnits.toLocaleString(
                                numLocale,
                              )}{' '}
                              /{' '}
                              {topBottomAnalysis.bottomUnits.toLocaleString(
                                numLocale,
                              )}{' '}
                              = {unitsRatioStr}
                            </span>
                          </div>
                          <div className="flex items-center justify-between px-3.5 py-2">
                            <span className="text-muted-foreground">
                              {t.secTB.metricValueLabel}
                            </span>
                            <span className="font-medium">
                              {formatEuro(topBottomAnalysis.topValue)} /{' '}
                              {formatEuro(topBottomAnalysis.bottomValue)} ={' '}
                              {valueRatioStr}
                            </span>
                          </div>
                          {calc.addTarget !== 'NONE' && (
                            <>
                              <div className="flex items-center justify-between px-3.5 py-2">
                                <span className="text-muted-foreground">
                                  {t.secTB.calcCeilOption}
                                </span>
                                <span className="font-semibold text-[#9E7C38]">
                                  +{calc.ceilAdd} {sideUnitLabel} SKU (→{' '}
                                  {calc.ceilNewTotal} ·{' '}
                                  {calc.ceilNewRatio !== null
                                    ? calc.ceilNewRatio.toFixed(2)
                                    : t.secTB.ratioNotAvail}
                                  )
                                </span>
                              </div>
                              {showRoundAlternative && (
                                <div className="flex items-center justify-between px-3.5 py-2">
                                  <span className="text-muted-foreground">
                                    {t.secTB.calcRoundOption}
                                  </span>
                                  <span className="font-semibold text-[#1B2A4A]">
                                    +{calc.roundAdd} {sideUnitLabel} SKU (→{' '}
                                    {calc.roundNewTotal} ·{' '}
                                    {calc.roundNewRatio !== null
                                      ? calc.roundNewRatio.toFixed(2)
                                      : t.secTB.ratioNotAvail}
                                    )
                                  </span>
                                </div>
                              )}
                            </>
                          )}
                        </div>
                      </div>

                      <div className="border border-[#B68D4C]/40 bg-[#FAF5EB] p-3.5 text-xs">
                        <p className="eyebrow text-[#9E7C38]">
                          {t.secTB.actionLabel}
                        </p>
                        <p className="mt-1 font-medium text-[#1B2A4A]">
                          {topBottomAnalysis.primaryActionText}
                        </p>
                      </div>
                    </div>
                  </div>

                  {/* TOP vs BOTTOM Subgroups Comparison */}
                  <div className="border border-border bg-card p-5">
                    <div className="border-b border-border/70 pb-3">
                      <h2 className="font-display text-2xl text-[#1B2A4A]">
                        {t.secTB.subgroupsTitle}
                      </h2>
                      <p className="mt-0.5 text-xs text-muted-foreground">
                        {t.secTB.subgroupsSub}
                      </p>
                    </div>

                    <div className="mt-4 grid gap-6 lg:grid-cols-2">
                      {(
                        [
                          {
                            title: t.secTB.topGroupHeader,
                            accent: NAVY,
                            list: topBottomAnalysis.topSubgroups,
                          },
                          {
                            title: t.secTB.bottomGroupHeader,
                            accent: CAMEL,
                            list: topBottomAnalysis.bottomSubgroups,
                          },
                        ] as const
                      ).map((panel) => (
                        <div key={panel.title}>
                          <p className="eyebrow mb-2 text-[#1B2A4A]">
                            {panel.title}
                          </p>
                          <div className="space-y-2.5">
                            {panel.list.map((sg) => (
                              <div
                                key={`${sg.macroAnalisi}-${sg.sottogruppo}`}
                                className="border border-border/70 bg-background px-3 py-2.5 text-xs"
                              >
                                <div className="flex items-center justify-between gap-2">
                                  <span className="font-semibold text-[#1B2A4A]">
                                    {sg.sottogruppo}
                                  </span>
                                  <span className="text-muted-foreground tabular-nums">
                                    {sg.orderSkus} / {sg.catalogSkus} SKU ·{' '}
                                    {sg.orderUnits.toLocaleString(numLocale)}{' '}
                                    {pcsUnit} · {sg.shareInsideMacroPct.toFixed(1)}%
                                  </span>
                                </div>
                                <div className="mt-1.5 h-1.5 w-full bg-secondary">
                                  <div
                                    className="h-full transition-all"
                                    style={{
                                      width: `${Math.min(100, sg.shareInsideMacroPct)}%`,
                                      backgroundColor: panel.accent,
                                    }}
                                  />
                                </div>
                              </div>
                            ))}
                            {panel.list.length > 0 && (() => {
                              const sgOrdSkus = panel.list.reduce(
                                (s, sg) => s + sg.orderSkus,
                                0,
                              );
                              const sgCatSkus = panel.list.reduce(
                                (s, sg) => s + sg.catalogSkus,
                                0,
                              );
                              const sgUnits = panel.list.reduce(
                                (s, sg) => s + sg.orderUnits,
                                0,
                              );
                              const sgShare = panel.list.reduce(
                                (s, sg) => s + sg.shareInsideMacroPct,
                                0,
                              );
                              return (
                                <div className="flex items-center justify-between gap-2 border-t-2 border-[#B68D4C] bg-[#EDE3D2] px-3 py-2 text-xs font-semibold text-[#1B2A4A] tabular-nums">
                                  <span>
                                    {lang === 'en' ? 'TOTAL' : 'TOTALE'}{' '}
                                    {panel.title}
                                  </span>
                                  <span>
                                    {sgOrdSkus} / {sgCatSkus} SKU ·{' '}
                                    {sgUnits.toLocaleString(numLocale)}{' '}
                                    {pcsUnit} · {sgShare.toFixed(1)}%
                                  </span>
                                </div>
                              );
                            })()}
                          </div>
                        </div>
                      ))}
                    </div>
                  </div>

                  {/* Full Macro Analisi Breakdown Table */}
                  <div className="border border-border bg-card p-5 overflow-x-auto">
                    <div className="mb-3">
                      <h2 className="font-display text-2xl text-[#1B2A4A]">
                        {t.secTB.macroTableTitle}
                      </h2>
                      <p className="text-xs text-muted-foreground">
                        {t.secTB.macroTableSub}
                      </p>
                    </div>
                    <table className="w-full text-xs">
                      <thead>
                        <tr className="border-b border-border text-left text-muted-foreground">
                          <th className="py-2 pr-3 font-medium">
                            {t.secTB.colMacro}
                          </th>
                          <th className="py-2 px-3 text-right font-medium">
                            {t.secTB.colOrderSkus}
                          </th>
                          <th className="py-2 px-3 text-right font-medium">
                            {t.secTB.colOrderSkuPct}
                          </th>
                          <th className="py-2 px-3 text-right font-medium">
                            {t.secTB.colCatalogSkus}
                          </th>
                          <th className="py-2 px-3 text-right font-medium">
                            {t.secTB.colCatalogPct}
                          </th>
                          <th className="py-2 px-3 text-right font-medium">
                            {t.secTB.colCoverage}
                          </th>
                          <th className="py-2 px-3 text-right font-medium">
                            {t.secTB.colStyles}
                          </th>
                          <th className="py-2 px-3 text-right font-medium">
                            {t.secTB.colUnits}
                          </th>
                          <th className="py-2 px-3 text-right font-medium">
                            {t.secTB.colAvgDepth}
                          </th>
                          <th className="py-2 px-3 text-right font-medium">
                            {t.secTB.colSellOutFullPrice}
                          </th>
                          <th className="py-2 pl-3 text-right font-medium">
                            {t.secTB.colValue}
                          </th>
                        </tr>
                      </thead>
                      <tbody>
                        {topBottomAnalysis.macroBreakdown.map((row) => {
                          const highlight =
                            row.macro === 'TOP' || row.macro === 'BOTTOM';
                          return (
                            <tr
                              key={row.macro}
                              className={cn(
                                'border-b border-border/60 last:border-0 tabular-nums',
                                highlight && 'bg-[#FAF5EB]/55',
                              )}
                            >
                              <td className="py-2 pr-3 font-semibold text-[#1B2A4A]">
                                {row.label}
                              </td>
                              <td className="py-2 px-3 text-right font-semibold text-[#1B2A4A]">
                                {row.orderSkus}
                              </td>
                              <td className="py-2 px-3 text-right">
                                {row.orderSkuPct.toFixed(1)}%
                              </td>
                              <td className="py-2 px-3 text-right text-muted-foreground">
                                {row.catalogSkus}
                              </td>
                              <td className="py-2 px-3 text-right text-muted-foreground">
                                {row.catalogSharePct.toFixed(1)}%
                              </td>
                              <td className="py-2 px-3 text-right font-medium text-[#9E7C38]">
                                {row.assortmentCoveragePct.toFixed(1)}%
                              </td>
                              <td className="py-2 px-3 text-right">
                                {row.orderStyles}
                              </td>
                              <td className="py-2 px-3 text-right">
                                {row.orderUnits.toLocaleString(numLocale)}
                              </td>
                              <td className="py-2 px-3 text-right">
                                {row.avgUnitsPerSku.toFixed(1)}
                              </td>
                              <td className="py-2 px-3 text-right font-medium text-[#4A6741]">
                                {row.sellOutPurchased > 0
                                  ? `${row.sellOutFullPricePct.toFixed(1)}% (${row.sellOutFullPriceSold}/${row.sellOutPurchased})`
                                  : '—'}
                              </td>
                              <td className="py-2 pl-3 text-right font-medium">
                                {formatEuro(row.orderValue)}
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                      {topBottomAnalysis.macroBreakdown.length > 0 && (() => {
                        const rows = topBottomAnalysis.macroBreakdown;
                        const sumOrdSkus = rows.reduce(
                          (s, r) => s + r.orderSkus,
                          0,
                        );
                        const sumOrdSkuPct = rows.reduce(
                          (s, r) => s + r.orderSkuPct,
                          0,
                        );
                        const sumCatSkus = rows.reduce(
                          (s, r) => s + r.catalogSkus,
                          0,
                        );
                        const sumCatSharePct = rows.reduce(
                          (s, r) => s + r.catalogSharePct,
                          0,
                        );
                        const totalCov =
                          sumCatSkus > 0 ? (sumOrdSkus / sumCatSkus) * 100 : 0;
                        const sumStyles = rows.reduce(
                          (s, r) => s + r.orderStyles,
                          0,
                        );
                        const sumUnits = rows.reduce(
                          (s, r) => s + r.orderUnits,
                          0,
                        );
                        const avgDepth =
                          sumOrdSkus > 0 ? sumUnits / sumOrdSkus : 0;
                        const sumValue = rows.reduce(
                          (s, r) => s + r.orderValue,
                          0,
                        );
                        return (
                          <tfoot>
                            <tr className="border-t-2 border-[#B68D4C] bg-[#EDE3D2] font-semibold text-[#1B2A4A] tabular-nums">
                              <td className="py-2.5 pr-3">
                                {lang === 'en' ? 'TOTAL' : lang === 'ru' ? 'ИТОГО' : 'TOTALE'}
                              </td>
                              <td className="py-2.5 px-3 text-right">
                                {sumOrdSkus}
                              </td>
                              <td className="py-2.5 px-3 text-right">
                                {sumOrdSkuPct.toFixed(1)}%
                              </td>
                              <td className="py-2.5 px-3 text-right">
                                {sumCatSkus}
                              </td>
                              <td className="py-2.5 px-3 text-right">
                                {sumCatSharePct.toFixed(1)}%
                              </td>
                              <td className="py-2.5 px-3 text-right text-[#9E7C38]">
                                {totalCov.toFixed(1)}%
                              </td>
                              <td className="py-2.5 px-3 text-right">
                                {sumStyles}
                              </td>
                              <td className="py-2.5 px-3 text-right">
                                {sumUnits.toLocaleString(numLocale)}
                              </td>
                              <td className="py-2.5 px-3 text-right">
                                {avgDepth.toFixed(1)}
                              </td>
                              <td className="py-2.5 px-3 text-right text-[#4A6741]">
                                {topBottomAnalysis.hasSellOutData
                                  ? `${topBottomAnalysis.totalSellOutFullPricePct.toFixed(1)}% (${topBottomAnalysis.totalSellOutFullPriceSold}/${topBottomAnalysis.totalSellOutPurchased})`
                                  : '—'}
                              </td>
                              <td className="py-2.5 pl-3 text-right">
                                {formatEuro(sumValue)}
                              </td>
                            </tr>
                          </tfoot>
                        );
                      })()}
                    </table>
                  </div>

                  {/* Ordered SKUs Inventory + Rebalance Catalog Suggestions */}
                  <div className="grid gap-6 lg:grid-cols-12">
                    <div className="border border-border bg-card p-5 lg:col-span-8">
                      <div className="flex flex-wrap items-center justify-between gap-3 border-b border-border pb-3">
                        <div>
                          <h2 className="font-display text-2xl text-[#1B2A4A]">
                            {t.secTB.skuTableTitle(filteredTopBottomSkus.length)}
                          </h2>
                          <p className="text-xs text-muted-foreground">
                            {t.secTB.skuTableSub}
                          </p>
                        </div>
                        <div className="relative">
                          <Search className="pointer-events-none absolute top-1/2 left-2.5 h-3.5 w-3.5 -translate-y-1/2 text-muted-foreground" />
                          <input
                            type="text"
                            value={tbSkuSearch}
                            onChange={(e) => setTbSkuSearch(e.target.value)}
                            placeholder={t.secTB.searchPlaceholder}
                            className="h-8 w-56 border border-input bg-background pl-8 pr-2.5 text-xs focus:outline-none focus:border-[#1B2A4A]"
                          />
                        </div>
                      </div>

                      <div className="mt-3 flex flex-wrap gap-1.5">
                        <button
                          type="button"
                          onClick={() => setTbMacroFilter('all')}
                          className={cn(
                            'cursor-pointer whitespace-nowrap border px-2.5 py-1 text-xs transition-colors',
                            tbMacroFilter === 'all'
                              ? 'border-[#1B2A4A] bg-[#1B2A4A] text-[#FBF9F5]'
                              : 'border-border bg-background hover:border-[#B68D4C]',
                          )}
                        >
                          {t.secTB.filterAll} ({topBottomAnalysis.totalOrderedSkus})
                        </button>
                        {topBottomAnalysis.macroBreakdown
                          .filter((m) => m.orderSkus > 0)
                          .map((m) => (
                            <button
                              key={m.macro}
                              type="button"
                              onClick={() => setTbMacroFilter(m.macro)}
                              className={cn(
                                'cursor-pointer whitespace-nowrap border px-2.5 py-1 text-xs transition-colors',
                                tbMacroFilter === m.macro
                                  ? 'border-[#1B2A4A] bg-[#1B2A4A] text-[#FBF9F5]'
                                  : 'border-border bg-background hover:border-[#B68D4C]',
                              )}
                            >
                              {m.label} ({m.orderSkus})
                            </button>
                          ))}
                      </div>

                      <div className="mt-3 overflow-x-auto">
                        {filteredTopBottomSkus.length === 0 ? (
                          <p className="py-12 text-center text-xs text-muted-foreground">
                            {t.secTB.emptySkus}
                          </p>
                        ) : (
                          <table className="w-full text-xs">
                            <thead>
                              <tr className="border-b border-border text-left text-muted-foreground">
                                <th className="py-2 pr-3 font-medium">
                                  {t.secTB.colStyle}
                                </th>
                                <th className="py-2 px-2 font-medium">
                                  {t.secTB.colColor}
                                </th>
                                <th className="py-2 px-2 font-medium">
                                  {t.secTB.colMacro}
                                </th>
                                <th className="py-2 px-2 font-medium">
                                  {t.secTB.colSubgroup}
                                </th>
                                <th className="py-2 px-2 text-right font-medium">
                                  {t.secTB.colUnits}
                                </th>
                                <th className="py-2 px-2 text-right font-medium">
                                  {t.secTB.colValue}
                                </th>
                                <th className="py-2 pl-2 font-medium">
                                  {t.secTB.colStatusMatch}
                                </th>
                              </tr>
                            </thead>
                            <tbody>
                              {filteredTopBottomSkus.slice(0, 100).map((item) => (
                                <tr
                                  key={item.skuKey}
                                  className="border-b border-border/60 last:border-0 hover:bg-secondary/30"
                                >
                                  <td className="py-2 pr-3">
                                    <div className="flex items-center gap-2.5">
                                      <RemoteImage
                                        src={item.image}
                                        alt={item.styleName}
                                        className="h-9 w-7 shrink-0 border border-border bg-background object-cover"
                                      />
                                      <div>
                                        <p className="font-semibold text-[#1B2A4A]">
                                          {item.styleName}
                                        </p>
                                        <p className="text-[11px] text-muted-foreground tabular-nums">
                                          #{item.styleNumber}
                                        </p>
                                      </div>
                                    </div>
                                  </td>
                                  <td className="py-2 px-2 text-muted-foreground">
                                    {item.colorName}
                                  </td>
                                  <td className="py-2 px-2">
                                    <span
                                      className={cn(
                                        'inline-block border px-2 py-0.5 text-[11px] font-semibold',
                                        item.macroAnalisi === 'TOP'
                                          ? 'border-[#1B2A4A]/30 bg-[#1B2A4A]/10 text-[#1B2A4A]'
                                          : item.macroAnalisi === 'BOTTOM'
                                            ? 'border-[#9E7C38]/40 bg-[#FAF5EB] text-[#9E7C38]'
                                            : 'border-border bg-secondary text-foreground',
                                      )}
                                    >
                                      {item.macroAnalisi}
                                    </span>
                                  </td>
                                  <td className="py-2 px-2 text-foreground">
                                    {item.sottogruppo}
                                  </td>
                                  <td className="py-2 px-2 text-right font-semibold tabular-nums">
                                    {item.units.toLocaleString(numLocale)}
                                  </td>
                                  <td className="py-2 px-2 text-right tabular-nums">
                                    {formatEuro(item.value)}
                                  </td>
                                  <td className="py-2 pl-2 text-[11px] text-muted-foreground whitespace-nowrap">
                                    {item.catalogMatched
                                      ? t.secTB.matchedCatalog
                                      : t.secTB.inferredRule}
                                  </td>
                                </tr>
                              ))}
                            </tbody>
                            <tfoot>
                              <tr className="border-t-2 border-[#B68D4C] bg-[#EDE3D2] font-semibold text-[#1B2A4A] tabular-nums">
                                <td colSpan={4} className="py-2.5 pr-3">
                                  {lang === 'en'
                                    ? `TOTAL (${filteredTopBottomSkus.length} SKUs)`
                                    : lang === 'ru'
                                      ? `ИТОГО (${filteredTopBottomSkus.length} SKU)`
                                      : `TOTALE (${filteredTopBottomSkus.length} SKU)`}
                                </td>
                                <td className="py-2.5 px-2 text-right">
                                  {filteredTopBottomSkus
                                    .reduce((s, i) => s + i.units, 0)
                                    .toLocaleString(numLocale)}
                                </td>
                                <td className="py-2.5 px-2 text-right">
                                  {formatEuro(
                                    filteredTopBottomSkus.reduce(
                                      (s, i) => s + i.value,
                                      0,
                                    ),
                                  )}
                                </td>
                                <td className="py-2.5 pl-2 text-[11px] whitespace-nowrap">
                                  {
                                    filteredTopBottomSkus.filter(
                                      (i) => i.catalogMatched,
                                    ).length
                                  }
                                  /{filteredTopBottomSkus.length} match
                                </td>
                              </tr>
                            </tfoot>
                          </table>
                        )}
                      </div>
                    </div>

                    <div className="border border-border bg-card p-5 lg:col-span-4">
                      <p className="eyebrow">
                        {t.secTB.suggestionsTitle(
                          topBottomAnalysis.recommendedPriorityMacro,
                        )}
                      </p>
                      <p className="mt-1 text-xs text-muted-foreground">
                        {t.secTB.suggestionsSub}
                      </p>

                      {topBottomAnalysis.recommendedCatalogSkus.length === 0 ? (
                        <p className="py-12 text-center text-xs text-muted-foreground">
                          {t.secTB.emptySuggestions}
                        </p>
                      ) : (
                        <div className="mt-4 space-y-2.5 max-h-[540px] overflow-y-auto pr-1">
                          {topBottomAnalysis.recommendedCatalogSkus.map((cand) => {
                            const grBadge =
                              cand.grList.length > 1
                                ? `GR ${cand.grList.slice(0, 2).join(', ')}${cand.grList.length > 2 ? ` +${cand.grList.length - 2}` : ''}`
                                : `GR ${cand.gr}`;
                            const lookText =
                              cand.completesLooks.length > 0
                                ? t.secTB.suggestionCompletesLook(
                                    cand.completesLooks.slice(0, 3).join(', '),
                                  )
                                : t.secTB.suggestionInLook(
                                    cand.inLooks.slice(0, 3).join(', '),
                                  );
                            const statusLabel = cand.alreadyOrdered
                              ? t.secTB.suggestionBadgeOrdered(cand.orderedUnits)
                              : cand.completesLooks.length > 0
                                ? t.secTB.suggestionBadgeNew
                                : t.secTB.suggestionBadgeNewInGr;

                            return (
                              <div
                                key={`${cand.joorStyleId}-${cand.colorDigits}-${cand.gr}`}
                                className="flex items-start gap-3 border border-border/70 bg-background p-2.5 text-xs"
                              >
                                <RemoteImage
                                  src={cand.image}
                                  alt={cand.styleName}
                                  className="h-14 w-10 shrink-0 border border-border bg-card object-cover"
                                />
                                <div className="min-w-0 flex-1">
                                  <div className="flex items-center justify-between gap-2">
                                    <p className="truncate font-semibold text-[#1B2A4A]">
                                      {cand.styleName}
                                    </p>
                                    <span
                                      className={cn(
                                        'shrink-0 border px-1.5 py-0.5 text-[10px] font-semibold',
                                        cand.macroAnalisi === 'TOP'
                                          ? 'border-[#1B2A4A]/30 bg-[#1B2A4A]/10 text-[#1B2A4A]'
                                          : 'border-[#9E7C38]/40 bg-[#FAF5EB] text-[#9E7C38]',
                                      )}
                                    >
                                      {cand.macroAnalisi}
                                    </span>
                                  </div>
                                  <p className="mt-0.5 truncate text-[11px] text-muted-foreground tabular-nums">
                                    #{cand.styleNumber} · {cand.sottogruppo}
                                    {cand.colorLabel && cand.colorLabel !== '—'
                                      ? ` · ${cand.colorLabel}`
                                      : ''}
                                  </p>
                                  <div className="mt-1.5 flex flex-wrap items-center gap-1.5">
                                    <span className="border border-[#1B2A4A]/20 bg-card px-1.5 py-0.5 text-[10px] font-semibold text-[#1B2A4A]">
                                      {grBadge}
                                    </span>
                                    {lookText && (
                                      <span className="text-[10px] font-medium text-[#1B2A4A]/85">
                                        {lookText}
                                      </span>
                                    )}
                                    <span
                                      className={cn(
                                        'ml-auto border px-1.5 py-0.5 text-[10px] font-medium',
                                        cand.alreadyOrdered
                                          ? 'border-border bg-secondary text-foreground'
                                          : 'border-emerald-300 bg-emerald-50 text-emerald-800',
                                      )}
                                    >
                                      {statusLabel}
                                    </span>
                                  </div>
                                </div>
                              </div>
                            );
                          })}
                        </div>
                      )}
                    </div>
                  </div>

                  {/* Detached Garderobe Blocks: Looks Breakdown (ordered by completeness) + Per-Garderobe Proposals */}
                  {topBottomAnalysis.orderedGarderobeBlocks.length > 0 && (
                    <div className="space-y-5">
                      <div className="border-b border-border pb-2">
                        <h2 className="font-display text-2xl text-[#1B2A4A]">
                          {lang === 'en'
                            ? `Garderobe Looks Breakdown & Rebalance Proposals (${topBottomAnalysis.orderedGarderobeBlocks.length})`
                            : lang === 'ru'
                              ? `Образы по Гардеробам и предложения по балансировке (${topBottomAnalysis.orderedGarderobeBlocks.length})`
                              : `Look per Garderobe & Capi Proposti (${topBottomAnalysis.orderedGarderobeBlocks.length})`}
                        </h2>
                        <p className="mt-0.5 text-xs text-muted-foreground">
                          {lang === 'en'
                            ? 'Ordered Garderobes sorted by completeness. Within each Garderobe, ordered looks appear first sorted by completeness, followed by remaining looks in collection file sequence. Proposed garments below indicate which looks they complete.'
                            : lang === 'ru'
                              ? 'Заказанные гардеробы отсортированы по полноте. Внутри каждого гардероба заказанные образы отсортированы по полноте, далее остальные в порядке коллекции. Ниже указаны предлагаемые модели и какие образы они дополняют.'
                              : 'Garderobe ordinati per completezza. In ogni Garderobe i look ordinati sono disposti per completezza, seguiti dagli altri look nella sequenza del file collezione. Sotto ogni Garderobe compaiono i capi proposti con indicato quale look completano.'}
                        </p>
                      </div>

                      {topBottomAnalysis.orderedGarderobeBlocks.map((blk) => (
                        <div
                          key={`tb-gr-block-${blk.gr}`}
                          className="border border-[#B68D4C]/60 bg-card shadow-xs"
                        >
                          {/* Garderobe Header */}
                          <div className="flex flex-wrap items-baseline justify-between gap-3 border-b border-[#B68D4C]/40 bg-[#FAF5EB] px-5 py-3.5">
                            <div className="flex items-baseline gap-3">
                              <span className="h-3 w-1.5 bg-[#1B2A4A]" />
                              <h3 className="font-display text-2xl text-[#1B2A4A]">
                                Garderobe {blk.gr}
                              </h3>
                            </div>
                            <div className="flex flex-wrap items-baseline gap-4 text-xs tabular-nums">
                              <span className="font-semibold text-[#9E7C38]">
                                {lang === 'en'
                                  ? `Completeness: ${blk.completeness.toFixed(0)}%`
                                  : lang === 'ru'
                                    ? `Полнота: ${blk.completeness.toFixed(0)}%`
                                    : `Completezza: ${blk.completeness.toFixed(0)}%`}
                              </span>
                              <span className="text-muted-foreground">
                                {blk.orderedLooksCount}/{blk.totalLooks}{' '}
                                {lang === 'en'
                                  ? 'ordered looks'
                                  : lang === 'ru'
                                    ? 'заказ. образов'
                                    : 'look ordinati'}{' '}
                                · {blk.completeLooks}/{blk.totalLooks}{' '}
                                {lang === 'en'
                                  ? 'complete'
                                  : lang === 'ru'
                                    ? 'полных'
                                    : 'completi'}{' '}
                                · {blk.units.toLocaleString(numLocale)} {pcsUnit} ·{' '}
                                {formatEuro(blk.value)}
                              </span>
                            </div>
                          </div>

                          {/* Looks in GarderobeDetailModal Card Format */}
                          <div className="divide-y divide-border px-5">
                            {blk.orderedLooks.map((lk) => (
                              <section
                                key={`tb-gr-${blk.gr}-look-${lk.look}`}
                                className="py-5"
                              >
                                <div className="flex flex-wrap items-baseline justify-between gap-3">
                                  <div className="flex items-center gap-2.5">
                                    <h4 className="font-display text-2xl text-foreground">
                                      Look {lk.look}
                                    </h4>
                                    <span
                                      className={cn(
                                        'border px-2 py-0.5 text-[10px] font-semibold tracking-wider uppercase',
                                        lk.isOrdered
                                          ? lk.completeness >= 100
                                            ? 'border-emerald-300 bg-emerald-50 text-emerald-800'
                                            : 'border-[#B68D4C]/50 bg-[#FAF5EB] text-[#9E7C38]'
                                          : 'border-border bg-secondary/50 text-muted-foreground',
                                      )}
                                    >
                                      {lk.isOrdered
                                        ? lk.completeness >= 100
                                          ? lang === 'en'
                                            ? 'Complete'
                                            : 'Completo'
                                          : lang === 'en'
                                            ? 'Ordered (Partial)'
                                            : 'Ordinato (Parz.)'
                                        : lang === 'en'
                                          ? 'Not ordered'
                                          : 'Non ordinato'}
                                    </span>
                                  </div>
                                  <div className="text-right tabular-nums">
                                    <p
                                      className={cn(
                                        'font-display text-2xl',
                                        lk.completeness >= 100
                                          ? 'text-emerald-700'
                                          : 'text-gold',
                                      )}
                                    >
                                      {lk.completeness.toFixed(0)}%
                                    </p>
                                    <p className="eyebrow">
                                      {lk.apparelMatched}/{lk.apparelTotal}{' '}
                                      {lang === 'en' ? 'apparel' : 'capi'} ·{' '}
                                      {lk.units} {pcsUnit} · €{' '}
                                      {Math.round(lk.value).toLocaleString(numLocale)}
                                    </p>
                                  </div>
                                </div>

                                <div className="mt-4 flex flex-wrap gap-3.5 pb-1">
                                  {lk.fotolook ? (
                                    <div className="w-28 shrink-0 sm:w-32">
                                      <div className="relative">
                                        <RemoteImage
                                          src={lk.fotolook}
                                          alt={`Look ${lk.look}`}
                                          className="h-36 w-28 border border-gold sm:h-40 sm:w-32"
                                        />
                                        <span className="bg-gold text-cream absolute left-0 top-0 px-1.5 py-0.5 text-[0.55rem] tracking-[0.18em]">
                                          LOOK {lk.look}
                                        </span>
                                      </div>
                                      <p className="mt-1.5 truncate font-display text-sm">
                                        Look {lk.look}
                                      </p>
                                      <p className="truncate text-[0.65rem] uppercase tracking-widest text-muted-foreground">
                                        GR {lk.gr} · Fotolook
                                      </p>
                                    </div>
                                  ) : null}

                                  {lk.items.map((item, idx) => (
                                    <div
                                      key={`${lk.look}-${item.styleNumber}-${item.order}-${idx}`}
                                      className="w-28 shrink-0 sm:w-32"
                                    >
                                      <div className="relative">
                                        <RemoteImage
                                          src={item.photo}
                                          alt={item.model}
                                          className={cn(
                                            'h-36 w-28 border sm:h-40 sm:w-32',
                                            item.matched
                                              ? 'border-border'
                                              : 'border-destructive',
                                          )}
                                        />
                                        <span
                                          className={cn(
                                            'absolute left-0 top-0 px-1.5 py-0.5 text-[0.55rem] tracking-[0.18em]',
                                            item.matched
                                              ? 'bg-success text-cream'
                                              : 'bg-destructive text-destructive-foreground',
                                          )}
                                        >
                                          {item.matched ? 'MATCHED' : 'MISSING'}
                                        </span>
                                      </div>
                                      <p className="mt-1.5 break-words font-display text-sm">
                                        {[item.model, item.colorCode]
                                          .filter(Boolean)
                                          .join(' - ')}
                                      </p>
                                      <p className="text-[0.7rem] text-gold tabular-nums">
                                        {item.units} {pcsUnit} · €{' '}
                                        {Math.round(item.value).toLocaleString(
                                          numLocale,
                                        )}
                                      </p>
                                    </div>
                                  ))}
                                </div>

                                {lk.missingLabels.length > 0 && (
                                  <p className="mt-2 text-xs text-muted-foreground">
                                    {lang === 'en'
                                      ? 'Missing to complete: '
                                      : 'Mancanti per completare: '}
                                    {lk.missingLabels.join(', ')}
                                  </p>
                                )}
                              </section>
                            ))}
                          </div>

                          {/* Proposed Garments Strictly Integrating THIS Garderobe */}
                          <div className="border-t border-[#B68D4C]/40 bg-[#FDFCF9] px-5 py-4">
                            <p className="eyebrow text-[#1B2A4A]">
                              {lang === 'en'
                                ? `Proposed Garments for Garderobe ${blk.gr} (${blk.proposals.length})`
                                : lang === 'ru'
                                  ? `Предлагаемые модели для Гардероба ${blk.gr} (${blk.proposals.length})`
                                  : `Capi Proposti per Garderobe ${blk.gr} (${blk.proposals.length})`}
                            </p>

                            {blk.proposals.length === 0 ? (
                              <p className="mt-2 text-xs text-muted-foreground">
                                {lang === 'en'
                                  ? `No additional ${topBottomAnalysis.recommendedPriorityMacro === 'BALANCED' ? 'TOP/BOTTOM' : topBottomAnalysis.recommendedPriorityMacro} garments available in Garderobe ${blk.gr}.`
                                  : `Nessun capo ${topBottomAnalysis.recommendedPriorityMacro === 'BALANCED' ? 'TOP/BOTTOM' : topBottomAnalysis.recommendedPriorityMacro} integrativo disponibile nel Garderobe ${blk.gr}.`}
                              </p>
                            ) : (
                              <div className="mt-3 grid gap-3 md:grid-cols-2 xl:grid-cols-3">
                                {blk.proposals.map((prop) => (
                                  <div
                                    key={`prop-${blk.gr}-${prop.joorStyleId}-${prop.colorDigits}`}
                                    className={cn(
                                      'flex items-start gap-3 border p-3 text-xs',
                                      prop.alreadyOrdered
                                        ? 'border-border/80 bg-secondary/30'
                                        : 'border-emerald-300/80 bg-background',
                                    )}
                                  >
                                    <RemoteImage
                                      src={prop.image}
                                      alt={prop.styleName}
                                      className="h-16 w-12 shrink-0 border border-border bg-card object-cover"
                                    />
                                    <div className="min-w-0 flex-1">
                                      <div className="flex items-center justify-between gap-2">
                                        <p className="truncate font-semibold text-[#1B2A4A]">
                                          {prop.styleName}
                                        </p>
                                        <span
                                          className={cn(
                                            'shrink-0 border px-1.5 py-0.5 text-[10px] font-semibold',
                                            prop.macroAnalisi === 'TOP'
                                              ? 'border-[#1B2A4A]/30 bg-[#1B2A4A]/10 text-[#1B2A4A]'
                                              : 'border-[#9E7C38]/40 bg-[#FAF5EB] text-[#9E7C38]',
                                          )}
                                        >
                                          {prop.macroAnalisi}
                                        </span>
                                      </div>
                                      <p className="mt-0.5 truncate text-[11px] text-muted-foreground tabular-nums">
                                        #{prop.styleNumber} · {prop.sottogruppo}
                                        {prop.colorLabel && prop.colorLabel !== '—'
                                          ? ` · ${prop.colorLabel}`
                                          : ''}
                                      </p>
                                      <p className="mt-1.5 text-[11px] font-semibold text-[#1B2A4A]">
                                        {!prop.alreadyOrdered &&
                                        prop.completesLooks.length > 0
                                          ? lang === 'en'
                                            ? `Completes Look: ${prop.completesLooks.join(', ')}`
                                            : lang === 'ru'
                                              ? `Дополняет образ: ${prop.completesLooks.join(', ')}`
                                              : `Completa Look: ${prop.completesLooks.join(', ')}`
                                          : lang === 'en'
                                            ? `In Garderobe Look: ${prop.inLooks.join(', ')}`
                                            : `Presente nei Look: ${prop.inLooks.join(', ')}`}
                                      </p>
                                      <div className="mt-1.5">
                                        <span
                                          className={cn(
                                            'inline-block border px-1.5 py-0.5 text-[10px] font-medium',
                                            prop.alreadyOrdered
                                              ? 'border-border bg-secondary text-foreground'
                                              : 'border-emerald-300 bg-emerald-50 text-emerald-800',
                                          )}
                                        >
                                          {prop.alreadyOrdered
                                            ? t.secTB.suggestionBadgeOrdered(
                                                prop.orderedUnits,
                                              )
                                            : t.secTB.suggestionBadgeNew}
                                        </span>
                                      </div>
                                    </div>
                                  </div>
                                ))}
                              </div>
                            )}
                          </div>
                        </div>
                      ))}
                    </div>
                  )}
                </>
              );
            })()}
          </section>
        )}

        {/* ===================== SEZIONE C: MATRICE COLORE ===================== */}
        {activeTab === 'colors' && (
          <section className="mt-6 space-y-6">
            {/* Traffic Light Banner */}
            <div
              className={cn(
                'flex flex-col gap-4 border p-5 sm:flex-row sm:items-center sm:justify-between',
                trafficColorTone.boxBg,
              )}
            >
              <div className="flex items-start gap-3">
                <span
                  aria-hidden="true"
                  className={cn(
                    'mt-1 h-3.5 w-3.5 shrink-0 rounded-full',
                    trafficColorTone.dotBg,
                  )}
                />
                <div>
                  <p className={cn('text-sm font-semibold', trafficColorTone.text)}>
                    {t.secB.trafficBannerPrefix} {colorAnalysis.trafficLight.label}
                  </p>
                  <p className="mt-1 text-xs text-foreground/80">
                    {colorAnalysis.trafficLight.summary} {t.secB.trafficTargetHint}
                  </p>
                </div>
              </div>

              <div className="flex shrink-0 gap-6 text-right tabular-nums">
                <div>
                  <p className="eyebrow">{t.secB.standardLabel}</p>
                  <p className="font-display text-2xl text-[#1B2A4A]">
                    {colorAnalysis.carryOverPct.toFixed(1)}%
                  </p>
                </div>
                <div>
                  <p className="eyebrow">{t.secB.fashionLabel}</p>
                  <p className="font-display text-2xl text-[#9E7C38]">
                    {colorAnalysis.fashionPct.toFixed(1)}%
                  </p>
                </div>
              </div>
            </div>

            {/* View Mode Selector + Dedicated Blocco 9 & Unclassified Strip */}
            <div className="flex flex-wrap items-center justify-between gap-3 border border-border bg-card px-5 py-3.5">
              <div className="flex flex-wrap items-center gap-2">
                <span className="eyebrow mr-1">{t.secB.viewLabel}</span>
                <button
                  type="button"
                  onClick={() => setColorViewMode('blocks')}
                  className={cn(
                    'cursor-pointer whitespace-nowrap border px-3.5 py-1.5 text-xs font-medium transition-colors',
                    colorViewMode === 'blocks'
                      ? 'border-[#1B2A4A] bg-[#1B2A4A] text-[#FBF9F5]'
                      : 'border-border bg-background hover:border-[#B68D4C]',
                  )}
                >
                  {t.secB.viewBlocks}
                </button>
                <button
                  type="button"
                  onClick={() => setColorViewMode('codes')}
                  className={cn(
                    'cursor-pointer whitespace-nowrap border px-3.5 py-1.5 text-xs font-medium transition-colors',
                    colorViewMode === 'codes'
                      ? 'border-[#1B2A4A] bg-[#1B2A4A] text-[#FBF9F5]'
                      : 'border-border bg-background hover:border-[#B68D4C]',
                  )}
                >
                  {t.secB.viewCodes}
                </button>
              </div>

              <div className="flex flex-wrap items-center gap-4 text-xs tabular-nums">
                <div className="flex items-center gap-2 border border-border bg-background px-3 py-1.5">
                  <span
                    className="h-2.5 w-2.5 shrink-0"
                    style={{backgroundColor: CAMEL}}
                  />
                  <span className="font-medium text-[#1B2A4A]">
                    {t.secB.blocco9Label}
                  </span>
                  <span className="font-semibold text-foreground">
                    {colorAnalysis.metalSummary.units.toLocaleString(numLocale)}{' '}
                    {pcsUnit} · {formatEuro(colorAnalysis.metalSummary.value)} (
                    {colorAnalysis.metalSummary.colorCount} {t.secB.codesSuffix})
                  </span>
                </div>

                {colorAnalysis.unclassifiedSummary.colorCount > 0 && (
                  <button
                    type="button"
                    onClick={() => {
                      setColorViewMode('blocks');
                      setExpandedBlocks((prev) => ({
                        ...prev,
                        unclassified: true,
                      }));
                    }}
                    className="cursor-pointer border border-amber-400 bg-amber-100 px-3 py-1.5 font-semibold text-amber-900 hover:bg-amber-200"
                  >
                    {t.secB.toClassifyBtn(
                      colorAnalysis.unclassifiedSummary.colorCount,
                      formatEuro(colorAnalysis.unclassifiedSummary.value),
                    )}
                  </button>
                )}
              </div>
            </div>

            {/* Donut Textile Split Card */}
            <div className="border border-border bg-card p-5">
              <div className="grid gap-6 md:grid-cols-12 md:items-center">
                <div className="md:col-span-5">
                  <h2 className="font-display text-2xl text-[#1B2A4A]">
                    {t.secB.donutTitle}
                  </h2>
                  <p className="text-xs text-muted-foreground">
                    {t.secB.donutSub(
                      formatEuro(colorAnalysis.textileBudget),
                      colorAnalysis.textileUnits.toLocaleString(numLocale),
                    )}
                  </p>
                  <div className="mt-4 grid grid-cols-2 gap-3 border-t border-border pt-3 text-xs tabular-nums">
                    <div>
                      <p className="text-muted-foreground">
                        {t.secB.standardBlocksSub}
                      </p>
                      <p className="font-semibold text-[#1B2A4A]">
                        {formatEuro(colorAnalysis.carryOverBudget)} ·{' '}
                        {colorAnalysis.carryOverUnits.toLocaleString(numLocale)}{' '}
                        {pcsUnit}
                      </p>
                    </div>
                    <div>
                      <p className="text-muted-foreground">
                        {t.secB.fashionBlocksSub}
                      </p>
                      <p className="font-semibold text-[#9E7C38]">
                        {formatEuro(colorAnalysis.fashionBudget)} ·{' '}
                        {colorAnalysis.fashionUnits.toLocaleString(numLocale)}{' '}
                        {pcsUnit}
                      </p>
                    </div>
                  </div>
                </div>

                <div className="md:col-span-7">
                  {colorAnalysis.textileBudget <= 0 ? (
                    <p className="py-10 text-center text-xs text-muted-foreground">
                      {t.secB.donutEmpty}
                    </p>
                  ) : (
                    <div className="h-[220px] w-full">
                      <ResponsiveContainer width="100%" height={220}>
                        <PieChart>
                          <Pie
                            data={donutData}
                            dataKey="value"
                            nameKey="name"
                            cx="50%"
                            cy="50%"
                            innerRadius={52}
                            outerRadius={82}
                            paddingAngle={2}
                          >
                            {donutData.map((entry) => (
                              <Cell key={entry.name} fill={entry.fill} />
                            ))}
                          </Pie>
                          <Tooltip
                            formatter={(val: unknown) =>
                              formatEuro(Number(val ?? 0))
                            }
                            contentStyle={{
                              backgroundColor: '#FDFCF9',
                              border: '1px solid #D9CFC0',
                              fontSize: '12px',
                            }}
                          />
                          <Legend wrapperStyle={{fontSize: '12px'}} />
                        </PieChart>
                      </ResponsiveContainer>
                    </div>
                  )}
                </div>
              </div>
            </div>

            {/* Side-by-Side: Budget per Macro-Blocco + Venduto a Prezzo Pieno per Macro-Blocco (%) */}
            <div className="grid gap-6 lg:grid-cols-2">
              <div className="border border-border bg-card p-5 flex flex-col justify-between">
                <div>
                  <h2 className="font-display text-2xl text-[#1B2A4A]">
                    {colorViewMode === 'blocks'
                      ? t.secB.stackedTitleBlocks
                      : t.secB.stackedTitleCodes}
                  </h2>
                  <p className="text-xs text-muted-foreground">
                    {colorViewMode === 'blocks'
                      ? t.secB.stackedSubBlocks
                      : t.secB.stackedSubCodes}
                  </p>

                  {(colorViewMode === 'blocks'
                    ? colorAnalysis.stackedByBlock
                    : colorAnalysis.stackedByGroup
                  ).length === 0 ? (
                    <p className="py-24 text-center text-xs text-muted-foreground">
                      {t.secB.stackedEmpty}
                    </p>
                  ) : (
                    <div className="mt-2 h-[300px] w-full">
                      <ResponsiveContainer width="100%" height={300}>
                        <BarChart
                          key={colorViewMode}
                          data={
                            colorViewMode === 'blocks'
                              ? colorAnalysis.stackedByBlock
                              : colorAnalysis.stackedByGroup
                          }
                          margin={{top: 12, right: 12, left: 4, bottom: 10}}
                        >
                          <CartesianGrid strokeDasharray="3 3" stroke="#E5DDD0" />
                          <XAxis
                            dataKey="group"
                            interval={0}
                            tick={{fontSize: 10, fill: CHARCOAL}}
                          />
                          <YAxis
                            tickFormatter={(v) => `€${Math.round(v / 1000)}k`}
                            tick={{fontSize: 11, fill: CHARCOAL}}
                          />
                          <Tooltip
                            formatter={(val: unknown, name: unknown) => [
                              formatEuro(Number(val ?? 0)),
                              String(name ?? ''),
                            ]}
                            contentStyle={{
                              backgroundColor: '#FDFCF9',
                              border: '1px solid #D9CFC0',
                              fontSize: '12px',
                            }}
                          />
                          {colorViewMode === 'codes' && (
                            <Legend wrapperStyle={{fontSize: '12px'}} />
                          )}
                          <Bar
                            dataKey="carryOverBudget"
                            name={`${t.secB.standardLabel} (€)`}
                            stackId="budget"
                            fill={NAVY}
                          >
                            {colorViewMode === 'blocks' &&
                              colorAnalysis.stackedByBlock.map((entry) => (
                                <Cell
                                  key={`co-${entry.blockId}`}
                                  fill={entry.swatchHex}
                                  stroke="#A89F91"
                                  strokeWidth={0.6}
                                />
                              ))}
                          </Bar>
                          <Bar
                            dataKey="fashionBudget"
                            name={`${t.secB.fashionLabel} (€)`}
                            stackId="budget"
                            fill={CAMEL}
                          >
                            {colorViewMode === 'blocks' &&
                              colorAnalysis.stackedByBlock.map((entry) => (
                                <Cell
                                  key={`fa-${entry.blockId}`}
                                  fill={entry.swatchHex}
                                  stroke="#A89F91"
                                  strokeWidth={0.6}
                                  fillOpacity={
                                    entry.carryOverBudget > 0 ? 0.72 : 1
                                  }
                                />
                              ))}
                          </Bar>
                        </BarChart>
                      </ResponsiveContainer>
                    </div>
                  )}
                </div>

                <div className="mt-3 flex flex-wrap items-center justify-between gap-2 border-t-2 border-[#B68D4C] bg-[#EDE3D2] px-3.5 py-2 text-xs font-semibold text-[#1B2A4A] tabular-nums">
                  <span>{lang === 'en' ? 'TOTAL TEXTILE' : 'TOTALE TESSILE'}</span>
                  <span>
                    {formatEuro(colorAnalysis.textileBudget)} ·{' '}
                    {colorAnalysis.textileUnits.toLocaleString(numLocale)}{' '}
                    {pcsUnit}
                  </span>
                </div>
              </div>

              <div className="border border-border bg-card p-5 flex flex-col justify-between">
                <div>
                  <h2 className="font-display text-2xl text-[#1B2A4A]">
                    {t.secB.sellOutBlockTitle}
                  </h2>
                  <p className="text-xs text-muted-foreground">
                    {t.secB.sellOutBlockSub}
                  </p>

                  {!colorAnalysis.hasSellOutData ||
                  colorAnalysis.sellOutByBlock.length === 0 ? (
                    <div className="my-12 border border-dashed border-border bg-background/60 p-8 text-center text-xs text-muted-foreground">
                      {t.secB.sellOutBlockEmpty}
                    </div>
                  ) : (
                    <div className="mt-2 h-[300px] w-full">
                      <ResponsiveContainer width="100%" height={300}>
                        <BarChart
                          data={colorAnalysis.sellOutByBlock}
                          margin={{top: 12, right: 12, left: -4, bottom: 10}}
                        >
                          <CartesianGrid strokeDasharray="3 3" stroke="#E5DDD0" />
                          <XAxis
                            dataKey="group"
                            interval={0}
                            tick={{fontSize: 10, fill: CHARCOAL}}
                          />
                          <YAxis
                            domain={[0, 100]}
                            tickFormatter={(v) => `${v}%`}
                            tick={{fontSize: 11, fill: CHARCOAL}}
                          />
                          <Tooltip
                            content={({active, payload}) => {
                              if (!active || !payload || payload.length === 0) {
                                return null;
                              }
                              const item = payload[0].payload as (typeof colorAnalysis.sellOutByBlock)[number];
                              return (
                                <div className="border border-[#D9CFC0] bg-[#FDFCF9] p-3 text-xs shadow-sm tabular-nums">
                                  <div className="flex items-center gap-2 font-semibold text-[#1B2A4A]">
                                    <span
                                      className="h-3 w-3 shrink-0 border border-black/20"
                                      style={{backgroundColor: item.swatchHex}}
                                    />
                                    <span>{item.title}</span>
                                  </div>
                                  <p className="mt-1.5 font-semibold text-[#4A6741]">
                                    {item.sellOutPct.toFixed(1)}%
                                  </p>
                                  <p className="mt-0.5 text-muted-foreground">
                                    {t.secB.sellOutSoldLabel}{' '}
                                    <strong className="text-foreground">
                                      {item.soldFullPrice.toLocaleString(numLocale)} {pcsUnit}
                                    </strong>
                                  </p>
                                  <p className="text-muted-foreground">
                                    {t.secB.sellOutPurchasedLabel}{' '}
                                    <strong className="text-foreground">
                                      {item.purchased.toLocaleString(numLocale)} {pcsUnit}
                                    </strong>
                                  </p>
                                </div>
                              );
                            }}
                          />
                          <Bar
                            dataKey="sellOutPct"
                            name={t.secB.colSellOutFullPrice}
                            radius={[2, 2, 0, 0]}
                            maxBarSize={42}
                          >
                            {colorAnalysis.sellOutByBlock.map((entry) => (
                              <Cell
                                key={`so-${entry.blockId}`}
                                fill={entry.swatchHex}
                                stroke="#A89F91"
                                strokeWidth={0.75}
                              />
                            ))}
                          </Bar>
                        </BarChart>
                      </ResponsiveContainer>
                    </div>
                  )}
                </div>

                <div className="mt-3 flex flex-wrap items-center justify-between gap-2 border-t-2 border-[#B68D4C] bg-[#EDE3D2] px-3.5 py-2 text-xs font-semibold text-[#1B2A4A] tabular-nums">
                  <span>{lang === 'en' ? 'TOTAL FULL-PRICE' : 'TOTALE PREZZO PIENO'}</span>
                  <span>
                    {colorAnalysis.hasSellOutData &&
                    colorAnalysis.totalSellOutFullPricePct !== null
                      ? `${colorAnalysis.totalSellOutFullPricePct.toFixed(1)}% (${colorAnalysis.totalSellOutSoldFullPrice.toLocaleString(numLocale)}/${colorAnalysis.totalSellOutPurchased.toLocaleString(numLocale)} ${pcsUnit})`
                      : '—'}
                  </span>
                </div>
              </div>
            </div>

            {/* Dedicated Clustered Color Bar Chart */}
            <div className="border border-border bg-card p-5">
              <div className="flex flex-col gap-3 border-b border-border pb-4 lg:flex-row lg:items-center lg:justify-between">
                <div>
                  <h2 className="font-display text-2xl text-[#1B2A4A]">
                    {t.secB.clusterChartTitle}
                  </h2>
                  <p className="text-xs text-muted-foreground">
                    {t.secB.clusterChartDesc}
                  </p>
                </div>

                <div className="no-print flex flex-wrap items-center gap-2">
                  <div className="inline-flex border border-border bg-background">
                    <button
                      type="button"
                      onClick={() => setClusterChartMetric('value')}
                      className={cn(
                        'cursor-pointer px-3 py-1.5 text-xs font-medium whitespace-nowrap',
                        clusterChartMetric === 'value'
                          ? 'bg-[#1B2A4A] text-[#FBF9F5]'
                          : 'text-foreground hover:bg-secondary/40',
                      )}
                    >
                      {t.secB.metricBudget}
                    </button>
                    <button
                      type="button"
                      onClick={() => setClusterChartMetric('units')}
                      className={cn(
                        'cursor-pointer px-3 py-1.5 text-xs font-medium whitespace-nowrap',
                        clusterChartMetric === 'units'
                          ? 'bg-[#1B2A4A] text-[#FBF9F5]'
                          : 'text-foreground hover:bg-secondary/40',
                      )}
                    >
                      {t.secB.metricUnits}
                    </button>
                  </div>

                  <div className="inline-flex border border-border bg-background">
                    <button
                      type="button"
                      onClick={() => setClusterChartColorMode('cluster')}
                      className={cn(
                        'cursor-pointer px-3 py-1.5 text-xs font-medium whitespace-nowrap',
                        clusterChartColorMode === 'cluster'
                          ? 'bg-[#1B2A4A] text-[#FBF9F5]'
                          : 'text-foreground hover:bg-secondary/40',
                      )}
                    >
                      {t.secB.colorModeCluster}
                    </button>
                    <button
                      type="button"
                      onClick={() => setClusterChartColorMode('variant')}
                      className={cn(
                        'cursor-pointer px-3 py-1.5 text-xs font-medium whitespace-nowrap',
                        clusterChartColorMode === 'variant'
                          ? 'bg-[#1B2A4A] text-[#FBF9F5]'
                          : 'text-foreground hover:bg-secondary/40',
                      )}
                    >
                      {t.secB.colorModeVariant}
                    </button>
                  </div>
                </div>
              </div>

              {/* Chromatic Cluster Legend & Filter Chips */}
              <div className="mt-3 flex flex-wrap items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => setSelectedColorCluster('all')}
                  className={cn(
                    'cursor-pointer whitespace-nowrap border px-2.5 py-1 text-xs transition-colors',
                    selectedColorCluster === 'all'
                      ? 'border-[#1B2A4A] bg-[#1B2A4A] text-[#FBF9F5]'
                      : 'border-border bg-background hover:border-[#B68D4C]',
                  )}
                >
                  {t.secB.allClustersBtn(colorAnalysis.clusteredEntries.length)}
                </button>
                {colorAnalysis.macroBlocks
                  .filter((b) => b.colorCount > 0)
                  .map((b) => {
                    const active = selectedColorCluster === b.id;
                    return (
                      <button
                        key={b.id}
                        type="button"
                        onClick={() =>
                          setSelectedColorCluster(active ? 'all' : b.id)
                        }
                        className={cn(
                          'inline-flex cursor-pointer items-center gap-1.5 whitespace-nowrap border px-2.5 py-1 text-xs transition-colors',
                          active
                            ? 'border-[#1B2A4A] bg-[#1B2A4A] text-[#FBF9F5]'
                            : 'border-border bg-background hover:border-[#B68D4C]',
                        )}
                      >
                        <span
                          aria-hidden="true"
                          className="h-3 w-3 shrink-0 border border-black/20"
                          style={{backgroundColor: b.swatchHex}}
                        />
                        <span>{b.shortTitle}</span>
                        <span
                          className={cn(
                            'tabular-nums',
                            active ? 'text-[#FBF9F5]/75' : 'text-muted-foreground',
                          )}
                        >
                          ({b.colorCount})
                        </span>
                      </button>
                    );
                  })}
              </div>

              {clusteredColorChartData.length === 0 ? (
                <p className="py-10 text-center text-xs text-muted-foreground">
                  {t.secB.clusterEmpty}
                </p>
              ) : (
                <div className="mt-4 overflow-x-auto pb-2">
                  <div
                    style={{
                      minWidth: Math.max(680, clusteredColorChartData.length * 40),
                      height: 350,
                    }}
                  >
                    <ResponsiveContainer width="100%" height={350}>
                      <BarChart
                        data={clusteredColorChartData}
                        margin={{top: 10, right: 16, left: 6, bottom: 72}}
                      >
                        <CartesianGrid strokeDasharray="3 3" stroke="#E5DDD0" />
                        <XAxis
                          dataKey="shortLabel"
                          interval={0}
                          angle={-38}
                          textAnchor="end"
                          height={84}
                          tick={{fontSize: 10.5, fill: CHARCOAL}}
                        />
                        <YAxis
                          tickFormatter={(v) =>
                            clusterChartMetric === 'value'
                              ? `€${v >= 1000 ? `${Math.round(v / 1000)}k` : v}`
                              : String(v)
                          }
                          tick={{fontSize: 11, fill: CHARCOAL}}
                        />
                        <Tooltip
                          content={({active, payload}) => {
                            if (!active || !payload || payload.length === 0) {
                              return null;
                            }
                            const item = payload[0]
                              .payload as (typeof clusteredColorChartData)[number];
                            const clsLabel =
                              item.classification === 'carryover'
                                ? t.secB.standardLabel
                                : item.classification === 'fashion'
                                  ? t.secB.fashionLabel
                                  : item.classification === 'metal'
                                    ? t.secB.metalShortExcluded
                                    : t.secB.toClassifyBadge;
                            return (
                              <div className="border border-[#D9CFC0] bg-[#FDFCF9] p-3 text-xs shadow-sm">
                                <div className="flex items-center gap-2 font-semibold text-[#1B2A4A]">
                                  <span
                                    className="h-3 w-3 shrink-0 border border-black/20"
                                    style={{backgroundColor: item.barFill}}
                                  />
                                  <span>{item.colorName}</span>
                                </div>
                                <p className="mt-1 text-muted-foreground">
                                  {item.macroBlockTitle} · {clsLabel}
                                </p>
                                <div className="mt-2 space-y-0.5 tabular-nums">
                                  <p>
                                    {t.secB.tooltipBudget}{' '}
                                    <span className="font-semibold text-foreground">
                                      {formatEuro(item.value)}
                                    </span>{' '}
                                    ({item.budgetSharePct.toFixed(1)}%)
                                  </p>
                                  <p>
                                    {t.secB.tooltipUnits}{' '}
                                    <span className="font-semibold text-foreground">
                                      {item.units.toLocaleString(numLocale)}{' '}
                                      {pcsUnit}
                                    </span>{' '}
                                    · {item.skuCount} SKU
                                  </p>
                                </div>
                              </div>
                            );
                          }}
                        />
                        <Bar
                          dataKey="metricVal"
                          name={
                            clusterChartMetric === 'value'
                              ? t.secB.metricBudget
                              : t.secB.metricUnits
                          }
                          radius={[2, 2, 0, 0]}
                          maxBarSize={42}
                        >
                          {clusteredColorChartData.map((entry) => (
                            <Cell
                              key={`cl-${entry.id}`}
                              fill={entry.barFill}
                              stroke="#A89F91"
                              strokeWidth={0.75}
                            />
                          ))}
                        </Bar>
                      </BarChart>
                    </ResponsiveContainer>
                  </div>
                  {clusteredColorChartData.length > 0 && (
                    <div className="mt-3 flex flex-wrap items-center justify-between gap-2 border-t-2 border-[#B68D4C] bg-[#EDE3D2] px-3.5 py-2 text-xs font-semibold text-[#1B2A4A] tabular-nums">
                      <span>
                        {lang === 'en'
                          ? `TOTAL DISTRIBUTION (${clusteredColorChartData.length} variants)`
                          : `TOTALE DISTRIBUZIONE (${clusteredColorChartData.length} varianti)`}
                      </span>
                      <span>
                        {clusteredColorChartData
                          .reduce((s, e) => s + e.units, 0)
                          .toLocaleString(numLocale)}{' '}
                        {pcsUnit} ·{' '}
                        {formatEuro(
                          clusteredColorChartData.reduce(
                            (s, e) => s + e.value,
                            0,
                          ),
                        )}{' '}
                        (
                        {clusteredColorChartData
                          .reduce(
                            (s, e) =>
                              s +
                              (e.classification === 'metal'
                                ? 0
                                : e.budgetSharePct),
                            0,
                          )
                          .toFixed(1)}
                        %)
                      </span>
                    </div>
                  )}
                </div>
              )}
            </div>

            {/* Interactive Macro-Blocks Accordion OR Single Color Code Table */}
            <div className="border border-border bg-card p-5">
              <div className="flex flex-col gap-3 border-b border-border pb-4 sm:flex-row sm:items-center sm:justify-between">
                <div>
                  <h2 className="font-display text-2xl text-[#1B2A4A]">
                    {colorViewMode === 'blocks'
                      ? t.secB.matrixTitleBlocks(filteredBlocks.length)
                      : t.secB.matrixTitleCodes(filteredColors.length)}
                  </h2>
                  <p className="text-xs text-muted-foreground">
                    {colorViewMode === 'blocks'
                      ? t.secB.matrixDescBlocks
                      : t.secB.matrixDescCodes}
                  </p>
                </div>

                <div className="no-print flex flex-wrap items-center gap-2">
                  <div className="relative">
                    <Search className="pointer-events-none absolute left-2.5 top-2 h-3.5 w-3.5 text-muted-foreground" />
                    <input
                      type="text"
                      value={colorSearch}
                      onChange={(e) => setColorSearch(e.target.value)}
                      placeholder={t.secB.searchColorPlaceholder}
                      className="h-8 border border-input bg-background pl-8 pr-3 text-xs"
                    />
                  </div>
                  {(
                    [
                      ['all', t.secB.filterAll],
                      ['carryover', t.secB.standardLabel],
                      ['fashion', t.secB.fashionLabel],
                    ] as const
                  ).map(([id, label]) => (
                    <button
                      key={id}
                      type="button"
                      onClick={() => setColorClassFilter(id)}
                      className={cn(
                        'cursor-pointer whitespace-nowrap border px-3 py-1.5 text-xs',
                        colorClassFilter === id
                          ? 'border-[#1B2A4A] bg-[#1B2A4A] text-[#FBF9F5]'
                          : 'border-border bg-background hover:border-[#B68D4C]',
                      )}
                    >
                      {label}
                    </button>
                  ))}
                  {Object.keys(colorOverrides).length > 0 && (
                    <Button
                      variant="outline"
                      size="sm"
                      onClick={() => setColorOverrides({})}
                    >
                      {t.secB.resetAutoBtn}
                    </Button>
                  )}
                </div>
              </div>

              {colorViewMode === 'blocks' ? (
                <div className="mt-3 overflow-x-auto">
                  <table className="w-full text-xs">
                    <thead>
                      <tr className="border-b border-border text-left text-muted-foreground">
                        <th className="py-2 pr-3 font-medium">
                          {t.secB.colBlock}
                        </th>
                        <th className="py-2 px-3 font-medium">
                          {t.secB.colClassAction}
                        </th>
                        <th className="py-2 px-3 text-right font-medium">
                          {t.secB.colVariants}
                        </th>
                        <th className="py-2 px-3 text-right font-medium">
                          {t.secB.colSku}
                        </th>
                        <th className="py-2 px-3 text-right font-medium">
                          {t.secB.colUnits}
                        </th>
                        <th className="py-2 px-3 text-right font-medium">
                          {t.secB.colWholesale}
                        </th>
                        <th className="py-2 px-3 text-right font-medium">
                          {t.secB.colTextilePct}
                        </th>
                        {colorAnalysis.hasSellOutData && (
                          <th className="py-2 pl-3 text-right font-medium">
                            {t.secB.colSellOutFullPrice}
                          </th>
                        )}
                      </tr>
                    </thead>
                    <tbody>
                      {filteredBlocks.map((block) => {
                        const isExpanded = Boolean(expandedBlocks[block.id]);
                        const hasChildren = block.entries.length > 0;
                        return (
                          <Fragment key={block.id}>
                            <tr
                              className={cn(
                                'border-b border-border/70 transition-colors',
                                block.isMetalBlock
                                  ? 'bg-[#FAF5EB]/70'
                                  : block.isUnclassifiedBlock
                                    ? 'bg-amber-50/70'
                                    : 'hover:bg-secondary/30',
                              )}
                            >
                              <td className="py-2.5 pr-3">
                                <button
                                  type="button"
                                  disabled={!hasChildren}
                                  onClick={() =>
                                    hasChildren && toggleBlockExpanded(block.id)
                                  }
                                  className={cn(
                                    'flex items-center gap-2 text-left',
                                    hasChildren
                                      ? 'cursor-pointer'
                                      : 'cursor-default opacity-65',
                                  )}
                                >
                                  {hasChildren ? (
                                    isExpanded ? (
                                      <ChevronDown className="h-4 w-4 shrink-0 text-[#1B2A4A]" />
                                    ) : (
                                      <ChevronRight className="h-4 w-4 shrink-0 text-muted-foreground" />
                                    )
                                  ) : (
                                    <span className="inline-block w-4 shrink-0" />
                                  )}
                                  <span
                                    aria-hidden="true"
                                    className="h-3.5 w-3.5 shrink-0 border border-border/60"
                                    style={{backgroundColor: block.swatchHex}}
                                  />
                                  <span className="font-semibold text-[#1B2A4A]">
                                    {block.title}
                                  </span>
                                  {block.classificationState === 'mixed' && (
                                    <span className="border border-border bg-background px-1.5 py-0.5 text-[10px] font-medium text-muted-foreground">
                                      {t.secB.mixedBadge}
                                    </span>
                                  )}
                                </button>
                              </td>

                              <td className="py-2.5 px-3">
                                {block.isMetalBlock ? (
                                  <span className="inline-block border border-[#B68D4C]/40 bg-[#FAF5EB] px-2.5 py-1 text-[11px] font-medium text-[#8C6B2F]">
                                    {t.secB.metalExcludedBadge}
                                  </span>
                                ) : (
                                  <div className="flex flex-wrap items-center gap-1.5">
                                    {block.isUnclassifiedBlock && (
                                      <button
                                        type="button"
                                        onClick={() =>
                                          toggleBlockExpanded(block.id)
                                        }
                                        className="cursor-pointer border border-amber-400 bg-amber-100 px-2 py-1 text-[11px] font-semibold text-amber-900 hover:bg-amber-200"
                                      >
                                        {t.secB.toClassifyBadge}
                                      </button>
                                    )}
                                    {hasChildren ? (
                                      <div className="inline-flex border border-border bg-background">
                                        <button
                                          type="button"
                                          onClick={() =>
                                            setWholeBlockClassification(
                                              block.id,
                                              'carryover',
                                            )
                                          }
                                          className={cn(
                                            'cursor-pointer whitespace-nowrap px-2.5 py-1 text-[11px] font-medium transition-colors',
                                            block.classificationState ===
                                              'carryover'
                                              ? 'bg-[#1B2A4A] text-[#FBF9F5]'
                                              : 'text-muted-foreground hover:text-foreground',
                                          )}
                                        >
                                          {t.secB.standardLabel}
                                        </button>
                                        <button
                                          type="button"
                                          onClick={() =>
                                            setWholeBlockClassification(
                                              block.id,
                                              'fashion',
                                            )
                                          }
                                          className={cn(
                                            'cursor-pointer whitespace-nowrap px-2.5 py-1 text-[11px] font-medium transition-colors',
                                            block.classificationState ===
                                              'fashion'
                                              ? 'bg-[#B68D4C] text-white'
                                              : 'text-muted-foreground hover:text-foreground',
                                          )}
                                        >
                                          {t.secB.fashionLabel}
                                        </button>
                                      </div>
                                    ) : (
                                      <span className="text-[11px] text-muted-foreground">
                                        {block.defaultClass === 'carryover'
                                          ? t.secB.standardLabel
                                          : t.secB.fashionLabel}{' '}
                                        · {t.secB.zeroOrdered}
                                      </span>
                                    )}
                                  </div>
                                )}
                              </td>

                              <td className="py-2.5 px-3 text-right tabular-nums">
                                {block.colorCount}
                              </td>
                              <td className="py-2.5 px-3 text-right tabular-nums">
                                {block.skuCount}
                              </td>
                              <td className="py-2.5 px-3 text-right tabular-nums">
                                {block.units.toLocaleString(numLocale)}
                              </td>
                              <td className="py-2.5 px-3 text-right font-medium tabular-nums">
                                {formatEuro(block.value)}
                              </td>
                              <td className="py-2.5 pl-3 text-right font-semibold text-[#1B2A4A] tabular-nums">
                                {block.isMetalBlock
                                  ? t.secB.exclShort
                                  : `${block.budgetSharePct.toFixed(1)}%`}
                              </td>
                              {colorAnalysis.hasSellOutData && (
                                <td className="py-2.5 pl-3 text-right font-medium text-[#4A6741] tabular-nums">
                                  {block.sellOutFullPricePct !== null
                                    ? `${block.sellOutFullPricePct.toFixed(1)}% (${block.sellOutSoldFullPrice}/${block.sellOutPurchased})`
                                    : '—'}
                                </td>
                              )}
                            </tr>

                            {isExpanded && hasChildren && (
                              <tr className="border-b border-border bg-background/80">
                                <td
                                  colSpan={colorAnalysis.hasSellOutData ? 8 : 7}
                                  className="px-6 py-3"
                                >
                                  <table className="w-full text-xs">
                                    <thead>
                                      <tr className="border-b border-border/70 text-left text-[11px] text-muted-foreground">
                                        <th className="py-1.5 pr-3 font-medium">
                                          {t.secB.colColorJoor}
                                        </th>
                                        <th className="py-1.5 px-2 font-medium">
                                          {t.secB.colPrimary}
                                        </th>
                                        <th className="py-1.5 px-2 font-medium">
                                          {t.secB.colAssign}
                                        </th>
                                        <th className="py-1.5 px-2 text-right font-medium">
                                          {t.secB.colSku}
                                        </th>
                                        <th className="py-1.5 px-2 text-right font-medium">
                                          {t.secB.colUnits}
                                        </th>
                                        <th className="py-1.5 px-2 text-right font-medium">
                                          {t.secB.colWholesale}
                                        </th>
                                        <th className="py-1.5 px-2 text-right font-medium">
                                          {t.secB.colTextilePct}
                                        </th>
                                        {activeSellOut && (
                                          <th className="py-1.5 pl-2 text-right font-medium">
                                            {t.secB.colSellThr}
                                          </th>
                                        )}
                                      </tr>
                                    </thead>
                                    <tbody>
                                      {block.entries.map((row) => {
                                        const isCarry =
                                          row.classification === 'carryover';
                                        const isFashion =
                                          row.classification === 'fashion';
                                        return (
                                          <tr
                                            key={row.id}
                                            className="border-b border-border/40 last:border-0"
                                          >
                                            <td className="py-1.5 pr-3 font-medium text-foreground">
                                              {row.colorName}
                                            </td>
                                            <td className="py-1.5 px-2 text-muted-foreground">
                                              {row.normalizedPrimary}
                                            </td>
                                            <td className="py-1.5 px-2">
                                              <div className="flex flex-wrap items-center gap-1.5">
                                                {row.classification ===
                                                  'unclassified' && (
                                                  <span className="border border-amber-400 bg-amber-100 px-2 py-0.5 text-[10px] font-semibold text-amber-900">
                                                    {t.secB.toClassifyBadge}
                                                  </span>
                                                )}
                                                {row.classification ===
                                                'metal' ? (
                                                  <span className="text-[11px] text-muted-foreground">
                                                    {t.secB.metalShortExcluded}
                                                  </span>
                                                ) : (
                                                  <div className="inline-flex border border-border bg-card">
                                                    <button
                                                      type="button"
                                                      onClick={() =>
                                                        setColorOverrides(
                                                          (prev) => ({
                                                            ...prev,
                                                            [row.id]:
                                                              'carryover',
                                                          }),
                                                        )
                                                      }
                                                      className={cn(
                                                        'cursor-pointer whitespace-nowrap px-2 py-0.5 text-[11px] font-medium transition-colors',
                                                        isCarry
                                                          ? 'bg-[#1B2A4A] text-[#FBF9F5]'
                                                          : 'text-muted-foreground hover:text-foreground',
                                                      )}
                                                    >
                                                      {t.secB.standardLabel}
                                                    </button>
                                                    <button
                                                      type="button"
                                                      onClick={() =>
                                                        setColorOverrides(
                                                          (prev) => ({
                                                            ...prev,
                                                            [row.id]:
                                                              'fashion',
                                                          }),
                                                        )
                                                      }
                                                      className={cn(
                                                        'cursor-pointer whitespace-nowrap px-2 py-0.5 text-[11px] font-medium transition-colors',
                                                        isFashion
                                                          ? 'bg-[#B68D4C] text-white'
                                                          : 'text-muted-foreground hover:text-foreground',
                                                      )}
                                                    >
                                                      {t.secB.fashionLabel}
                                                    </button>
                                                  </div>
                                                )}
                                              </div>
                                            </td>
                                            <td className="py-1.5 px-2 text-right tabular-nums">
                                              {row.skuCount}
                                            </td>
                                            <td className="py-1.5 px-2 text-right tabular-nums">
                                              {row.units.toLocaleString(
                                                numLocale,
                                              )}
                                            </td>
                                            <td className="py-1.5 px-2 text-right font-medium tabular-nums">
                                              {formatEuro(row.value)}
                                            </td>
                                            <td className="py-1.5 px-2 text-right tabular-nums">
                                              {row.classification === 'metal'
                                                ? t.secB.exclShort
                                                : `${row.budgetSharePct.toFixed(1)}%`}
                                            </td>
                                            {activeSellOut && (
                                              <td className="py-1.5 pl-2 text-right tabular-nums">
                                                {row.sellThroughPct !==
                                                undefined ? (
                                                  <span
                                                    className={cn(
                                                      'font-medium',
                                                      row.lowCoverageAlert
                                                        ? 'text-[#B91C1C]'
                                                        : 'text-emerald-800',
                                                    )}
                                                  >
                                                    {row.sellThroughPct.toFixed(
                                                      1,
                                                    )}
                                                    %
                                                  </span>
                                                ) : (
                                                  '—'
                                                )}
                                              </td>
                                            )}
                                          </tr>
                                        );
                                      })}
                                    </tbody>
                                    {block.entries.length > 0 && (
                                      <tfoot>
                                        <tr className="border-t-2 border-[#B68D4C] bg-[#EDE3D2] font-semibold text-[#1B2A4A] tabular-nums">
                                          <td colSpan={3} className="py-2 pr-3">
                                            {lang === 'en'
                                              ? `BLOCK TOTAL (${block.entries.length})`
                                              : lang === 'ru'
                                                ? `ИТОГО БЛОК (${block.entries.length})`
                                                : `TOTALE BLOCCO (${block.entries.length})`}
                                          </td>
                                          <td className="py-2 px-2 text-right">
                                            {block.entries.reduce(
                                              (s, r) => s + r.skuCount,
                                              0,
                                            )}
                                          </td>
                                          <td className="py-2 px-2 text-right">
                                            {block.entries
                                              .reduce((s, r) => s + r.units, 0)
                                              .toLocaleString(numLocale)}
                                          </td>
                                          <td className="py-2 px-2 text-right">
                                            {formatEuro(
                                              block.entries.reduce(
                                                (s, r) => s + r.value,
                                                0,
                                              ),
                                            )}
                                          </td>
                                          <td className="py-2 px-2 text-right">
                                            {block.isMetalBlock
                                              ? t.secB.exclShort
                                              : `${block.entries
                                                  .reduce(
                                                    (s, r) =>
                                                      s +
                                                      (r.classification ===
                                                      'metal'
                                                        ? 0
                                                        : r.budgetSharePct),
                                                    0,
                                                  )
                                                  .toFixed(1)}%`}
                                          </td>
                                          {activeSellOut && (
                                            <td className="py-2 pl-2 text-right">
                                              —
                                            </td>
                                          )}
                                        </tr>
                                      </tfoot>
                                    )}
                                  </table>
                                </td>
                              </tr>
                            )}
                          </Fragment>
                        );
                      })}
                    </tbody>
                    {filteredBlocks.length > 0 && (
                      <tfoot>
                        <tr className="border-t-2 border-[#B68D4C] bg-[#EDE3D2] font-semibold text-[#1B2A4A] tabular-nums">
                          <td colSpan={2} className="py-2.5 pr-3">
                            {lang === 'en'
                              ? `TOTAL (${filteredBlocks.length} blocks)`
                              : lang === 'ru'
                                ? `ИТОГО (${filteredBlocks.length} блоков)`
                                : `TOTALE (${filteredBlocks.length} blocchi)`}
                          </td>
                          <td className="py-2.5 px-3 text-right">
                            {filteredBlocks.reduce(
                              (s, b) => s + b.colorCount,
                              0,
                            )}
                          </td>
                          <td className="py-2.5 px-3 text-right">
                            {filteredBlocks.reduce((s, b) => s + b.skuCount, 0)}
                          </td>
                          <td className="py-2.5 px-3 text-right">
                            {filteredBlocks
                              .reduce((s, b) => s + b.units, 0)
                              .toLocaleString(numLocale)}
                          </td>
                          <td className="py-2.5 px-3 text-right">
                            {formatEuro(
                              filteredBlocks.reduce((s, b) => s + b.value, 0),
                            )}
                          </td>
                          <td className="py-2.5 pl-3 text-right">
                            {filteredBlocks
                              .reduce(
                                (s, b) =>
                                  s + (b.isMetalBlock ? 0 : b.budgetSharePct),
                                0,
                              )
                              .toFixed(1)}
                            %
                          </td>
                          {colorAnalysis.hasSellOutData && (
                            <td className="py-2.5 pl-3 text-right text-[#4A6741]">
                              {colorAnalysis.totalSellOutFullPricePct !== null
                                ? `${colorAnalysis.totalSellOutFullPricePct.toFixed(1)}% (${colorAnalysis.totalSellOutSoldFullPrice}/${colorAnalysis.totalSellOutPurchased})`
                                : '—'}
                            </td>
                          )}
                        </tr>
                      </tfoot>
                    )}
                  </table>
                </div>
              ) : (
                <div className="mt-3 overflow-x-auto">
                  <table className="w-full text-xs">
                    <thead>
                      <tr className="border-b border-border text-left text-muted-foreground">
                        <th className="py-2 pr-3 font-medium">
                          {t.secB.colColorJoor}
                        </th>
                        <th className="py-2 px-3 font-medium">
                          {t.secB.colBlock}
                        </th>
                        <th className="py-2 px-3 font-medium">
                          {t.secB.colClassAction}
                        </th>
                        <th className="py-2 px-3 text-right font-medium">
                          {t.secB.colSku}
                        </th>
                        <th className="py-2 px-3 text-right font-medium">
                          {t.secB.colUnits}
                        </th>
                        <th className="py-2 px-3 text-right font-medium">
                          {t.secB.metricBudget}
                        </th>
                        <th className="py-2 px-3 text-right font-medium">
                          {t.secB.colTextilePct}
                        </th>
                        {activeSellOut && (
                          <th className="py-2 pl-3 text-right font-medium">
                            {t.secB.colSellThrFull}
                          </th>
                        )}
                      </tr>
                    </thead>
                    <tbody>
                      {filteredColors.map((row) => {
                        const isCarry = row.classification === 'carryover';
                        const isFashion = row.classification === 'fashion';
                        return (
                          <tr
                            key={row.id}
                            className="border-b border-border/60 last:border-0 hover:bg-secondary/30"
                          >
                            <td className="py-2.5 pr-3 font-medium text-foreground">
                              <p>{row.colorName}</p>
                              <p className="text-[11px] text-muted-foreground">
                                {t.secB.colPrimary}: {row.normalizedPrimary}
                              </p>
                            </td>
                            <td className="py-2.5 px-3 text-muted-foreground">
                              {row.macroBlockTitle}
                            </td>
                            <td className="py-2.5 px-3">
                              {row.classification === 'metal' ? (
                                <span className="border border-[#B68D4C]/40 bg-[#FAF5EB] px-2 py-1 text-[11px] font-medium text-[#8C6B2F]">
                                  {t.secB.metalShortExcluded}
                                </span>
                              ) : (
                                <div className="flex flex-wrap items-center gap-1.5">
                                  {row.classification === 'unclassified' && (
                                    <button
                                      type="button"
                                      onClick={() =>
                                        setColorOverrides((prev) => ({
                                          ...prev,
                                          [row.id]: 'fashion',
                                        }))
                                      }
                                      className="cursor-pointer border border-amber-400 bg-amber-100 px-2 py-0.5 text-[11px] font-semibold text-amber-900 hover:bg-amber-200"
                                    >
                                      {t.secB.toClassifyBadge}
                                    </button>
                                  )}
                                  <div className="inline-flex border border-border bg-background">
                                    <button
                                      type="button"
                                      onClick={() =>
                                        setColorOverrides((prev) => ({
                                          ...prev,
                                          [row.id]: 'carryover',
                                        }))
                                      }
                                      className={cn(
                                        'cursor-pointer whitespace-nowrap px-2.5 py-1 text-[11px] font-medium transition-colors',
                                        isCarry
                                          ? 'bg-[#1B2A4A] text-[#FBF9F5]'
                                          : 'text-muted-foreground hover:text-foreground',
                                      )}
                                    >
                                      {t.secB.standardLabel}
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() =>
                                        setColorOverrides((prev) => ({
                                          ...prev,
                                          [row.id]: 'fashion',
                                        }))
                                      }
                                      className={cn(
                                        'cursor-pointer whitespace-nowrap px-2.5 py-1 text-[11px] font-medium transition-colors',
                                        isFashion
                                          ? 'bg-[#B68D4C] text-white'
                                          : 'text-muted-foreground hover:text-foreground',
                                      )}
                                    >
                                      {t.secB.fashionLabel}
                                    </button>
                                  </div>
                                </div>
                              )}
                            </td>
                            <td className="py-2.5 px-3 text-right tabular-nums">
                              {row.skuCount}
                            </td>
                            <td className="py-2.5 px-3 text-right tabular-nums">
                              {row.units.toLocaleString(numLocale)}
                            </td>
                            <td className="py-2.5 px-3 text-right font-medium tabular-nums">
                              {formatEuro(row.value)}
                            </td>
                            <td className="py-2.5 px-3 text-right font-medium text-[#1B2A4A] tabular-nums">
                              {row.classification === 'metal'
                                ? t.secB.exclShort
                                : `${row.budgetSharePct.toFixed(1)}%`}
                            </td>
                            {activeSellOut && (
                              <td className="py-2.5 pl-3 text-right tabular-nums">
                                {row.sellThroughPct !== undefined ? (
                                  <span
                                    className={cn(
                                      'font-medium',
                                      row.lowCoverageAlert
                                        ? 'text-[#B91C1C]'
                                        : 'text-emerald-800',
                                    )}
                                  >
                                    {row.sellThroughPct.toFixed(1)}%
                                    {row.lowCoverageAlert
                                      ? t.secB.lowCoverageSuffix
                                      : ''}
                                  </span>
                                ) : (
                                  <span className="text-muted-foreground">—</span>
                                )}
                              </td>
                            )}
                          </tr>
                        );
                      })}
                    </tbody>
                    {filteredColors.length > 0 && (
                      <tfoot>
                        <tr className="border-t-2 border-[#B68D4C] bg-[#EDE3D2] font-semibold text-[#1B2A4A] tabular-nums">
                          <td colSpan={3} className="py-2.5 pr-3">
                            {lang === 'en'
                              ? `TOTAL (${filteredColors.length} colors)`
                              : lang === 'ru'
                                ? `ИТОГО (${filteredColors.length} цветов)`
                                : `TOTALE (${filteredColors.length} colori)`}
                          </td>
                          <td className="py-2.5 px-3 text-right">
                            {filteredColors.reduce((s, r) => s + r.skuCount, 0)}
                          </td>
                          <td className="py-2.5 px-3 text-right">
                            {filteredColors
                              .reduce((s, r) => s + r.units, 0)
                              .toLocaleString(numLocale)}
                          </td>
                          <td className="py-2.5 px-3 text-right">
                            {formatEuro(
                              filteredColors.reduce((s, r) => s + r.value, 0),
                            )}
                          </td>
                          <td className="py-2.5 px-3 text-right">
                            {filteredColors
                              .reduce(
                                (s, r) =>
                                  s +
                                  (r.classification === 'metal'
                                    ? 0
                                    : r.budgetSharePct),
                                0,
                              )
                              .toFixed(1)}
                            %
                          </td>
                          {activeSellOut && (
                            <td className="py-2.5 pl-3 text-right">—</td>
                          )}
                        </tr>
                      </tfoot>
                    )}
                  </table>
                </div>
              )}
            </div>
          </section>
        )}

        {/* ===================== SEZIONE C: PROFONDITÀ VS AMPIEZZA ===================== */}
        {activeTab === 'depth' && (
          <section className="mt-6 space-y-6">
            {/* Scatter Plot + Summary */}
            <div className="grid gap-6 lg:grid-cols-12">
              <div className="border border-border bg-card p-5 lg:col-span-8">
                <div className="mb-3 flex flex-wrap items-baseline justify-between gap-2">
                  <div>
                    <h2 className="font-display text-2xl text-[#1B2A4A]">
                      {t.secC.matrixTitle}
                    </h2>
                    <p className="text-xs text-muted-foreground">
                      {t.secC.matrixSub}
                    </p>
                  </div>
                  <span className="text-xs text-muted-foreground tabular-nums">
                    {t.secC.iconicsBadge(
                      depthAnalysis.iconicCount,
                      depthAnalysis.hasSellOutIconics,
                    )}
                  </span>
                </div>

                <div className="h-[320px] w-full">
                  <ResponsiveContainer width="100%" height={320}>
                    <ScatterChart
                      margin={{top: 16, right: 20, left: -6, bottom: 10}}
                    >
                      <CartesianGrid strokeDasharray="3 3" stroke="#E5DDD0" />
                      <XAxis
                        type="number"
                        dataKey="optionVariants"
                        name={t.secC.colVariants}
                        allowDecimals={false}
                        tick={{fontSize: 11, fill: CHARCOAL}}
                        label={{
                          value: t.secC.xAxisLabel,
                          position: 'insideBottom',
                          offset: -4,
                          fontSize: 11,
                          fill: '#6E655B',
                        }}
                      />
                      <YAxis
                        type="number"
                        dataKey="avgDepthPerSize"
                        name={t.secC.colAvgDepth}
                        tick={{fontSize: 11, fill: CHARCOAL}}
                        label={{
                          value: t.secC.yAxisLabel,
                          angle: -90,
                          position: 'insideLeft',
                          fontSize: 11,
                          fill: '#6E655B',
                        }}
                      />
                      <ZAxis
                        type="number"
                        dataKey="value"
                        range={[50, 360]}
                        name={t.secC.colBudget}
                      />
                      <Tooltip
                        cursor={{strokeDasharray: '3 3'}}
                        content={({active, payload}) => {
                          if (!active || !payload?.length) return null;
                          const item = payload[0]?.payload as
                            | (typeof depthAnalysis.skus)[number]
                            | undefined;
                          if (!item) return null;
                          return (
                            <div className="border border-border bg-card p-3 text-xs shadow-sm">
                              <p className="font-semibold text-[#1B2A4A]">
                                {item.styleName} · {item.colorName}
                              </p>
                              <p className="text-muted-foreground">
                                {item.categoryLabel} · {riskLabels[item.risk]}
                              </p>
                              <p className="mt-1 tabular-nums">
                                {t.secC.tooltipVariants} {item.optionVariants} ·{' '}
                                {t.secC.tooltipDepth}{' '}
                                {item.avgDepthPerSize.toFixed(1)}
                              </p>
                              <p className="tabular-nums">
                                {t.secC.tooltipSizes4648}{' '}
                                {item.size46Qty.toFixed(1)} /{' '}
                                {item.size48Qty.toFixed(1)} {pcsUnit} ·{' '}
                                {formatEuro(item.value)}
                              </p>
                            </div>
                          );
                        }}
                      />
                      <Legend wrapperStyle={{fontSize: '12px'}} />
                      <ReferenceLine
                        y={3}
                        stroke={CAMEL}
                        strokeDasharray="4 4"
                        label={{
                          value: t.secC.refThreshold,
                          position: 'insideTopRight',
                          fill: '#8C6B2F',
                          fontSize: 11,
                        }}
                      />
                      <Scatter
                        name={t.secC.scatterHigh}
                        data={scatterGroups.high}
                        fill={CRIMSON}
                      />
                      <Scatter
                        name={t.secC.scatterMed}
                        data={scatterGroups.medium}
                        fill={AMBER}
                      />
                      <Scatter
                        name={t.secC.scatterLow}
                        data={scatterGroups.low}
                        fill={SAGE}
                      />
                    </ScatterChart>
                  </ResponsiveContainer>
                </div>
              </div>

              {/* What-If Simulator */}
              <div className="border border-border bg-card p-5 lg:col-span-4">
                <div className="flex items-center gap-2">
                  <TrendingUp className="h-4 w-4 text-[#1B2A4A]" />
                  <p className="eyebrow">{t.secC.whatIfEyebrow}</p>
                </div>
                <h2 className="mt-1 font-display text-2xl text-[#1B2A4A]">
                  {t.secC.whatIfTitle}
                </h2>
                <p className="mt-1 text-xs text-muted-foreground">
                  {t.secC.whatIfDesc}
                </p>

                <div className="mt-4">
                  <div className="flex justify-between text-xs">
                    <span>{t.secC.cutSliderLabel}</span>
                    <span className="font-semibold text-[#1B2A4A] tabular-nums">
                      {cutPercent}% ({whatIf.skusCutCount} SKU)
                    </span>
                  </div>
                  <input
                    type="range"
                    min={0}
                    max={50}
                    step={5}
                    value={cutPercent}
                    onChange={(e) => setCutPercent(Number(e.target.value))}
                    className="mt-1.5 w-full accent-[#1B2A4A]"
                  />
                </div>

                <div className="mt-4 grid grid-cols-2 gap-3 border-t border-border pt-4 text-xs tabular-nums">
                  <div className="border border-border bg-background p-3">
                    <p className="text-muted-foreground">
                      {t.secC.freedBudgetLabel}
                    </p>
                    <p className="mt-1 font-display text-xl text-[#9E7C38]">
                      {formatEuro(whatIf.freedBudget)}
                    </p>
                    <p className="text-muted-foreground">
                      {t.secC.reallocatedUnits(
                        whatIf.freedUnits.toLocaleString(numLocale),
                      )}
                    </p>
                  </div>
                  <div className="border border-border bg-background p-3">
                    <p className="text-muted-foreground">
                      {t.secC.iconicDepthLabel}
                    </p>
                    <p className="mt-1 font-display text-xl text-emerald-800">
                      {whatIf.beforeAvgDepthIconic.toFixed(1)} →{' '}
                      {whatIf.afterAvgDepthIconic.toFixed(1)}
                    </p>
                    <p className="text-muted-foreground">
                      {t.secC.avgUnitsPerSize}
                    </p>
                  </div>
                  <div className="border border-border bg-background p-3">
                    <p className="text-muted-foreground">
                      {t.secC.highRiskSkuLabel}
                    </p>
                    <p className="mt-1 font-display text-xl text-[#1B2A4A]">
                      {whatIf.beforeHighRiskCount} → {whatIf.afterHighRiskCount}
                    </p>
                  </div>
                  <div className="border border-border bg-background p-3">
                    <p className="text-muted-foreground">
                      {t.secC.netCollectionLabel}
                    </p>
                    <p className="mt-1 font-display text-xl text-[#1B2A4A]">
                      {whatIf.skusRemainingCount} SKU
                    </p>
                  </div>
                </div>

                {whatIf.boostedIconics.length > 0 && (
                  <div className="mt-4 border-t border-border pt-3 text-xs">
                    <p className="eyebrow">{t.secC.topBoostedLabel}</p>
                    <ul className="mt-2 space-y-1.5">
                      {whatIf.boostedIconics.slice(0, 4).map((ic) => (
                        <li
                          key={ic.skuKey}
                          className="flex items-center justify-between gap-2 tabular-nums"
                        >
                          <span className="truncate font-medium">
                            {ic.styleName} · {ic.colorName}
                          </span>
                          <span className="shrink-0 font-semibold text-emerald-800">
                            +{ic.addedUnits} {pcsUnit} ({ic.afterUnits})
                          </span>
                        </li>
                      ))}
                    </ul>
                  </div>
                )}
              </div>
            </div>

            {/* Analytical Broken-Sizes Risk Table */}
            <div className="border border-border bg-card p-5">
              <div className="flex flex-col gap-3 border-b border-border pb-4 sm:flex-row sm:items-center sm:justify-between">
                <div>
                  <h2 className="font-display text-2xl text-[#1B2A4A]">
                    {t.secC.riskTableTitle(filteredSkus.length)}
                  </h2>
                  <p className="text-xs text-muted-foreground">
                    {t.secC.riskTableDesc}
                  </p>
                </div>

                <div className="no-print flex flex-wrap items-center gap-2">
                  <div className="relative">
                    <Search className="pointer-events-none absolute left-2.5 top-2 h-3.5 w-3.5 text-muted-foreground" />
                    <input
                      type="text"
                      value={skuSearch}
                      onChange={(e) => setSkuSearch(e.target.value)}
                      placeholder={t.secC.searchSkuPlaceholder}
                      className="h-8 border border-input bg-background pl-8 pr-3 text-xs"
                    />
                  </div>
                  {(
                    [
                      ['all', t.secB.filterAll],
                      ['high', t.secC.filterHigh],
                      ['medium', t.secC.filterMedium],
                      ['iconic', t.secC.filterIconic],
                    ] as const
                  ).map(([id, label]) => (
                    <button
                      key={id}
                      type="button"
                      onClick={() => setSkuRiskFilter(id)}
                      className={cn(
                        'cursor-pointer whitespace-nowrap border px-3 py-1.5 text-xs',
                        skuRiskFilter === id
                          ? 'border-[#1B2A4A] bg-[#1B2A4A] text-[#FBF9F5]'
                          : 'border-border bg-background hover:border-[#B68D4C]',
                      )}
                    >
                      {label}
                    </button>
                  ))}
                </div>
              </div>

              <div className="mt-3 overflow-x-auto">
                <table className="w-full text-xs">
                  <thead>
                    <tr className="border-b border-border text-left text-muted-foreground">
                      <th className="py-2 pr-3 font-medium">
                        {t.secC.colModel}
                      </th>
                      <th className="py-2 px-3 font-medium">
                        {t.secC.colColor}
                      </th>
                      <th className="py-2 px-3 text-right font-medium">
                        {t.secC.colVariants}
                      </th>
                      <th className="py-2 px-3 text-right font-medium">
                        {t.secC.colTotalUnits}
                      </th>
                      <th className="py-2 px-3 text-right font-medium">
                        {t.secC.colSizes4648}
                      </th>
                      <th className="py-2 px-3 text-right font-medium">
                        {t.secC.colAvgDepth}
                      </th>
                      <th className="py-2 px-3 text-right font-medium">
                        {t.secC.colBudget}
                      </th>
                      {activeSellOut && (
                        <th className="py-2 px-3 text-right font-medium">
                          {t.secB.colSellThr}
                        </th>
                      )}
                      <th className="py-2 pl-3 font-medium">
                        {t.secC.colStatusAction}
                      </th>
                    </tr>
                  </thead>
                  <tbody>
                    {filteredSkus.slice(0, 120).map((sku) => {
                      const isHigh = sku.risk === 'high';
                      const isMed = sku.risk === 'medium';
                      return (
                        <tr
                          key={sku.skuKey}
                          className={cn(
                            'border-b border-border/60 last:border-0',
                            isHigh
                              ? 'bg-red-50/55 hover:bg-red-50/80'
                              : 'hover:bg-secondary/30',
                          )}
                        >
                          <td className="py-2 pr-3">
                            <div className="flex items-center gap-2.5">
                              <RemoteImage
                                src={sku.image}
                                alt={sku.styleName}
                                className="h-11 w-9 shrink-0 border border-border"
                              />
                              <div className="min-w-0">
                                <p className="font-medium text-foreground">
                                  {sku.styleName}
                                  {sku.isIconic && (
                                    <span className="ml-1.5 text-[10px] font-semibold uppercase tracking-wider text-[#9E7C38]">
                                      · {t.secC.iconicTag}
                                    </span>
                                  )}
                                </p>
                                <p className="text-[11px] text-muted-foreground">
                                  {sku.categoryLabel} · GR {sku.gr}
                                </p>
                              </div>
                            </div>
                          </td>
                          <td className="py-2 px-3">{sku.colorName}</td>
                          <td className="py-2 px-3 text-right tabular-nums">
                            {sku.optionVariants}
                          </td>
                          <td className="py-2 px-3 text-right font-medium tabular-nums">
                            {sku.units.toLocaleString(numLocale)}
                          </td>
                          <td
                            className={cn(
                              'py-2 px-3 text-right font-semibold tabular-nums',
                              isHigh
                                ? 'text-[#B91C1C]'
                                : isMed
                                  ? 'text-amber-800'
                                  : 'text-emerald-800',
                            )}
                          >
                            {sku.size46Qty.toFixed(1)} /{' '}
                            {sku.size48Qty.toFixed(1)} {pcsUnit}
                          </td>
                          <td className="py-2 px-3 text-right tabular-nums">
                            {sku.avgDepthPerSize.toFixed(1)}
                          </td>
                          <td className="py-2 px-3 text-right font-medium tabular-nums">
                            {formatEuro(sku.value)}
                          </td>
                          {activeSellOut && (
                            <td className="py-2 px-3 text-right tabular-nums">
                              {sku.sellThroughPct !== undefined
                                ? `${sku.sellThroughPct.toFixed(1)}%`
                                : '—'}
                            </td>
                          )}
                          <td className="py-2 pl-3">
                            <p
                              className={cn(
                                'font-semibold',
                                isHigh
                                  ? 'text-[#B91C1C]'
                                  : isMed
                                    ? 'text-amber-800'
                                    : 'text-emerald-800',
                              )}
                            >
                              {riskLabels[sku.risk]}
                            </p>
                            <p className="text-[11px] text-muted-foreground">
                              {sku.recommendation}
                            </p>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                  {filteredSkus.length > 0 && (() => {
                    const sumVariants = filteredSkus.reduce(
                      (s, k) => s + k.optionVariants,
                      0,
                    );
                    const sumUnits = filteredSkus.reduce(
                      (s, k) => s + k.units,
                      0,
                    );
                    const sum46 = filteredSkus.reduce(
                      (s, k) => s + k.size46Qty,
                      0,
                    );
                    const sum48 = filteredSkus.reduce(
                      (s, k) => s + k.size48Qty,
                      0,
                    );
                    const avgDepth =
                      filteredSkus.reduce((s, k) => s + k.avgDepthPerSize, 0) /
                      filteredSkus.length;
                    const sumValue = filteredSkus.reduce(
                      (s, k) => s + k.value,
                      0,
                    );
                    const highCnt = filteredSkus.filter(
                      (k) => k.risk === 'high',
                    ).length;
                    const medCnt = filteredSkus.filter(
                      (k) => k.risk === 'medium',
                    ).length;
                    return (
                      <tfoot>
                        <tr className="border-t-2 border-[#B68D4C] bg-[#EDE3D2] font-semibold text-[#1B2A4A] tabular-nums">
                          <td colSpan={2} className="py-2.5 pr-3">
                            {lang === 'en'
                              ? `TOTAL (${filteredSkus.length} SKUs)`
                              : lang === 'ru'
                                ? `ИТОГО (${filteredSkus.length} SKU)`
                                : `TOTALE (${filteredSkus.length} SKU)`}
                          </td>
                          <td className="py-2.5 px-3 text-right">
                            {sumVariants}
                          </td>
                          <td className="py-2.5 px-3 text-right">
                            {sumUnits.toLocaleString(numLocale)}
                          </td>
                          <td className="py-2.5 px-3 text-right">
                            {Math.round(sum46)} / {Math.round(sum48)} {pcsUnit}
                          </td>
                          <td className="py-2.5 px-3 text-right">
                            {avgDepth.toFixed(1)}
                          </td>
                          <td className="py-2.5 px-3 text-right">
                            {formatEuro(sumValue)}
                          </td>
                          {activeSellOut && (
                            <td className="py-2.5 px-3 text-right">—</td>
                          )}
                          <td className="py-2.5 pl-3 text-[11px]">
                            {highCnt} high · {medCnt} med
                          </td>
                        </tr>
                      </tfoot>
                    );
                  })()}
                </table>
                {filteredSkus.length > 120 && (
                  <p className="mt-3 text-center text-xs text-muted-foreground">
                    {t.secC.limitNotice(filteredSkus.length)}
                  </p>
                )}
              </div>
            </div>
          </section>
        )}

        {/* ===================== SEZIONE D: AUDIT ORDINE VS STORICO (1/12) ===================== */}
        {activeTab === 'audit' && (
          <section className="mt-6 space-y-6">
            {/* Benchmark Management & Data Source Bar */}
            <div className="border border-border bg-card p-5 space-y-4">
              <div className="flex flex-col gap-4 lg:flex-row lg:items-center lg:justify-between">
                <div className="flex items-start gap-3">
                  <div
                    className={cn(
                      'mt-0.5 flex h-9 w-9 shrink-0 items-center justify-center border',
                      auditAnalysis.mode === 'benchmark'
                        ? 'border-emerald-300 bg-emerald-50 text-emerald-800'
                        : 'border-border bg-secondary text-muted-foreground',
                    )}
                  >
                    <Database className="h-4 w-4" />
                  </div>
                  <div>
                    <div className="flex flex-wrap items-center gap-2">
                      {auditAnalysis.mode === 'benchmark' ? (
                        <span className="inline-flex items-center gap-1.5 border border-emerald-300 bg-emerald-50 px-2.5 py-0.5 text-[11px] font-semibold text-emerald-900">
                          <span className="h-2 w-2 rounded-full bg-emerald-600" />
                          {t.secD.benchmarkActiveBadge(
                            benchmarkState.fileName,
                            benchmarkState.cutOffLabel,
                          )}
                        </span>
                      ) : (
                        <span className="inline-flex items-center gap-1.5 border border-border bg-secondary px-2.5 py-0.5 text-[11px] font-semibold text-foreground">
                          <span className="h-2 w-2 rounded-full bg-slate-400" />
                          {t.secD.standaloneBadge}
                        </span>
                      )}
                      {benchmarkLoading && (
                        <span className="text-xs text-muted-foreground">
                          {t.secD.loadingHist}
                        </span>
                      )}
                    </div>
                    <p className="mt-1.5 text-xs text-muted-foreground">
                      {auditAnalysis.mode === 'benchmark'
                        ? t.secD.benchmarkMeta(
                            benchmarkStores.length,
                            benchmarkState.rows.length,
                          )
                        : t.secD.standaloneMeta}
                    </p>
                  </div>
                </div>

                <div className="no-print flex flex-wrap items-center gap-2">
                  <Button
                    variant="outline"
                    size="sm"
                    className="whitespace-nowrap border-[#1B2A4A]/30 text-[#1B2A4A] hover:bg-[#1B2A4A]/5"
                    onClick={() => benchmarkInputRef.current?.click()}
                  >
                    <Upload className="h-3.5 w-3.5" />
                    {t.secD.uploadCurveBtn}
                  </Button>

                  {(!benchmarkState.isDefault || benchmarkState.isCleared) && (
                    <Button
                      variant="outline"
                      size="sm"
                      className="whitespace-nowrap border-[#B68D4C]/60 text-[#9E7C38] hover:bg-[#FAF5EB]"
                      onClick={() => {
                        void loadDefaultHistoricalBenchmark(true);
                        toast.success(t.secD.restoreDbToast);
                      }}
                    >
                      <RefreshCw className="h-3.5 w-3.5" />
                      {t.secD.restoreDbBtn}
                    </Button>
                  )}

                  {auditAnalysis.mode === 'benchmark' && !confirmClearBenchmark && (
                    <Button
                      variant="outline"
                      size="sm"
                      className="whitespace-nowrap text-destructive border-destructive/30 hover:bg-destructive/5"
                      onClick={() => setConfirmClearBenchmark(true)}
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                      {t.secD.clearCurveBtn}
                    </Button>
                  )}
                </div>
              </div>

              {/* Inline non-native delete confirmation */}
              {confirmClearBenchmark && (
                <div className="flex flex-wrap items-center justify-between gap-3 border border-red-300 bg-red-50/70 px-4 py-2.5 text-xs text-red-900">
                  <span>
                    {t.secD.confirmClearMsg(benchmarkState.fileName)}
                  </span>
                  <div className="flex items-center gap-2">
                    <Button
                      variant="outline"
                      size="sm"
                      className="h-7 px-3 text-xs bg-white"
                      onClick={() => setConfirmClearBenchmark(false)}
                    >
                      {t.cancel}
                    </Button>
                    <Button
                      size="sm"
                      className="h-7 px-3 text-xs bg-[#B91C1C] text-white hover:bg-[#991B1B]"
                      onClick={handleClearBenchmarkConfirmed}
                    >
                      {t.secD.confirmClearBtn}
                    </Button>
                  </div>
                </div>
              )}

              {/* Order Input Source + Sub-View Toggle + Store Mapping */}
              <div className="flex flex-col gap-3 border-t border-border/70 pt-3.5 lg:flex-row lg:items-center lg:justify-between">
                <div className="flex flex-wrap items-center gap-2 text-xs">
                  <span className="eyebrow mr-1">{t.secD.orderSourceLabel}</span>
                  <button
                    type="button"
                    onClick={() => {
                      setCustomAuditOrders(null);
                      setCustomAuditOrderName(null);
                    }}
                    className={cn(
                      'cursor-pointer whitespace-nowrap border px-3 py-1.5 font-medium transition-colors',
                      !customAuditOrders
                        ? 'border-[#1B2A4A] bg-[#1B2A4A] text-[#FBF9F5]'
                        : 'border-border bg-background hover:border-[#B68D4C]',
                    )}
                  >
                    {t.secD.activeOrderBtn(orders.length)}
                  </button>
                  <button
                    type="button"
                    onClick={() => auditOrderInputRef.current?.click()}
                    className={cn(
                      'inline-flex items-center gap-1.5 cursor-pointer whitespace-nowrap border px-3 py-1.5 font-medium transition-colors',
                      customAuditOrders
                        ? 'border-[#1B2A4A] bg-[#1B2A4A] text-[#FBF9F5]'
                        : 'border-border bg-background hover:border-[#B68D4C]',
                    )}
                  >
                    <Upload className="h-3 w-3" />
                    {customAuditOrderName
                      ? t.secD.customOrderFile(customAuditOrderName)
                      : t.secD.uploadOrderBtn}
                  </button>

                  {auditAnalysis.mode === 'benchmark' && (
                    <label className="ml-0 flex items-center gap-1.5 sm:ml-2">
                      <span className="text-muted-foreground whitespace-nowrap">
                        {t.secD.targetHistLabel}
                      </span>
                      <select
                        value={auditFallbackStore}
                        onChange={(e) => setAuditFallbackStore(e.target.value)}
                        className="h-8 border border-input bg-background px-2 text-xs"
                      >
                        <option value="__AUTO__">{t.secD.targetAuto}</option>
                        <option value="__CONSOLIDATED__">
                          {t.secD.targetConsolidated}
                        </option>
                        {benchmarkStores.map((st) => (
                          <option key={st.code} value={st.code}>
                            {st.code} · {st.name}
                          </option>
                        ))}
                      </select>
                    </label>
                  )}
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  <div className="inline-flex border border-border bg-background">
                    <button
                      type="button"
                      onClick={() => setAuditSubView('executive')}
                      className={cn(
                        'cursor-pointer px-3 py-1.5 text-xs font-medium whitespace-nowrap',
                        auditSubView === 'executive'
                          ? 'bg-[#1B2A4A] text-[#FBF9F5]'
                          : 'text-foreground hover:bg-secondary/40',
                      )}
                    >
                      {t.secD.subExecutive}
                    </button>
                    <button
                      type="button"
                      onClick={() => setAuditSubView('buyer')}
                      className={cn(
                        'cursor-pointer px-3 py-1.5 text-xs font-medium whitespace-nowrap',
                        auditSubView === 'buyer'
                          ? 'bg-[#1B2A4A] text-[#FBF9F5]'
                          : 'text-foreground hover:bg-secondary/40',
                      )}
                    >
                      {t.secD.subBuyer}
                    </button>
                  </div>

                  <Button
                    variant="outline"
                    size="sm"
                    className="whitespace-nowrap"
                    onClick={() => {
                      exportAuditReportCsv(
                        auditAnalysis,
                        benchmarkState.fileName,
                        lang,
                      );
                      toast.success(t.secD.exportCsvToast);
                    }}
                  >
                    <FileDown className="h-3.5 w-3.5" />
                    {t.secD.exportCsvBtn}
                  </Button>
                  <Button
                    variant="outline"
                    size="sm"
                    className="whitespace-nowrap"
                    onClick={() => {
                      toast.info(t.secD.exportXlsxToast);
                      exportAuditReportXlsx(
                        auditAnalysis,
                        benchmarkState.fileName,
                        lang,
                      ).catch((err) => {
                        console.error(err);
                        toast.error(t.secD.exportXlsxError);
                      });
                    }}
                  >
                    <FileSpreadsheet className="h-3.5 w-3.5" />
                    {t.secD.exportXlsxBtn}
                  </Button>
                </div>
              </div>
            </div>

            {/* 4 Executive Audit KPIs */}
            <div className="grid gap-4 sm:grid-cols-2 xl:grid-cols-4">
              <div className="border border-border bg-card p-5">
                <p className="eyebrow">{t.secD.kpiOrderedTitle}</p>
                <p className="mt-2 font-display text-3xl text-[#1B2A4A] tabular-nums">
                  {auditAnalysis.kpis.totalOrderedUnits.toLocaleString(
                    numLocale,
                  )}{' '}
                  <span className="text-base font-sans text-muted-foreground">
                    {pcsUnit}
                  </span>
                </p>
                <p className="mt-1.5 text-xs text-muted-foreground tabular-nums">
                  {auditAnalysis.mode === 'benchmark'
                    ? t.secD.kpiOrderedBench(
                        auditAnalysis.kpis.totalHistoricalSellIn.toLocaleString(
                          numLocale,
                        ),
                      )
                    : t.secD.kpiOrderedStandalone}
                </p>
              </div>

              <div className="border border-border bg-card p-5">
                <p className="eyebrow">{t.secD.kpiAlignTitle}</p>
                <p
                  className={cn(
                    'mt-2 font-display text-3xl tabular-nums',
                    auditAnalysis.kpis.globalAlignmentScore >= 85
                      ? 'text-emerald-800'
                      : auditAnalysis.kpis.globalAlignmentScore >= 70
                        ? 'text-amber-800'
                        : 'text-[#B91C1C]',
                  )}
                >
                  {auditAnalysis.kpis.globalAlignmentScore.toFixed(1)}%
                </p>
                <p className="mt-1.5 text-xs text-muted-foreground tabular-nums">
                  {t.secD.kpiAlignSub(
                    auditAnalysis.kpis.alignedRowsCount,
                    auditAnalysis.kpis.totalRowsCount,
                  )}
                </p>
              </div>

              <div className="border border-border bg-card p-5">
                <p className="eyebrow">{t.secD.kpiOverTitle}</p>
                <p className="mt-2 font-display text-3xl text-[#B91C1C] tabular-nums">
                  +
                  {auditAnalysis.kpis.overBuyingUnits.toLocaleString(numLocale)}{' '}
                  <span className="text-base font-sans text-muted-foreground">
                    {pcsUnit}
                  </span>
                </p>
                <p className="mt-1.5 text-xs text-muted-foreground tabular-nums">
                  {auditAnalysis.kpis.overBuyingValue > 0
                    ? t.secD.kpiOverValSub(
                        formatEuro(auditAnalysis.kpis.overBuyingValue),
                      )
                    : t.secD.kpiOverFallback}
                </p>
              </div>

              <div className="border border-border bg-card p-5">
                <p className="eyebrow">{t.secD.kpiUnderTitle}</p>
                <p className="mt-2 font-display text-3xl text-[#B45309] tabular-nums">
                  -
                  {auditAnalysis.kpis.underBuyingUnits.toLocaleString(
                    numLocale,
                  )}{' '}
                  <span className="text-base font-sans text-muted-foreground">
                    {pcsUnit}
                  </span>
                </p>
                <p className="mt-1.5 text-xs text-muted-foreground tabular-nums">
                  {auditAnalysis.kpis.conflictCount > 0
                    ? t.secD.kpiConflictsSub(auditAnalysis.kpis.conflictCount)
                    : t.secD.kpiUnderFallback}
                </p>
              </div>
            </div>

            {/* ======== SUB-VISTA 1: VISTA EXECUTIVE (PRODUCT MANAGER) ======== */}
            {auditSubView === 'executive' && (
              <div className="grid gap-6 lg:grid-cols-12">
                {/* Matrice di Rischio Negozio x Categoria */}
                <div className="border border-border bg-card p-5 lg:col-span-8">
                  <div className="flex flex-wrap items-baseline justify-between gap-2 border-b border-border pb-3">
                    <div>
                      <h2 className="font-display text-2xl text-[#1B2A4A]">
                        {t.secD.matrixTitle}
                      </h2>
                      <p className="text-xs text-muted-foreground">
                        {t.secD.matrixSub}
                      </p>
                    </div>
                    <span className="text-xs text-muted-foreground">
                      {t.secD.matrixLegend}
                    </span>
                  </div>

                  {auditAnalysis.matrixCells.length === 0 ? (
                    <p className="py-8 text-center text-xs text-muted-foreground">
                      {t.secD.matrixEmpty}
                    </p>
                  ) : (
                    <div className="mt-4 overflow-x-auto">
                      <table className="w-full text-xs">
                        <thead>
                          <tr className="border-b border-border text-left text-muted-foreground">
                            <th className="py-2 pr-3 font-medium">
                              {t.secD.colStoreDest}
                            </th>
                            {auditAnalysis.categoryList.map((cat) => (
                              <th
                                key={cat}
                                className="py-2 px-2 text-center font-medium whitespace-nowrap"
                              >
                                {cat}
                              </th>
                            ))}
                          </tr>
                        </thead>
                        <tbody>
                          {auditAnalysis.storeList.map((st) => (
                            <tr
                              key={st.code}
                              className="border-b border-border/60 last:border-0"
                            >
                              <td className="py-2.5 pr-3">
                                <p className="font-semibold text-[#1B2A4A]">
                                  {st.name}
                                </p>
                                <p className="text-[11px] text-muted-foreground">
                                  {st.code}
                                </p>
                              </td>
                              {auditAnalysis.categoryList.map((cat) => {
                                const cell = auditAnalysis.matrixCells.find(
                                  (c) =>
                                    c.codiceNegozio === st.code &&
                                    c.categoriaMerceologica === cat,
                                );
                                if (!cell) {
                                  return (
                                    <td
                                      key={cat}
                                      className="py-2 px-2 text-center text-muted-foreground/50"
                                    >
                                      —
                                    </td>
                                  );
                                }
                                const tone =
                                  cell.status === 'green'
                                    ? 'border-emerald-300 bg-emerald-50/75 text-emerald-900 hover:bg-emerald-100/80'
                                    : cell.status === 'amber'
                                      ? 'border-amber-300 bg-amber-50/80 text-amber-900 hover:bg-amber-100/80'
                                      : 'border-red-300 bg-red-50/80 text-red-900 hover:bg-red-100/80';
                                return (
                                  <td key={cat} className="py-2 px-1.5 text-center">
                                    <button
                                      type="button"
                                      onClick={() => {
                                        setAuditFilterStore(st.code);
                                        setAuditFilterCategory(cat);
                                        setAuditFilterScale('all');
                                        setAuditFilterStatus('all');
                                        setAuditSubView('buyer');
                                      }}
                                      className={cn(
                                        'w-full cursor-pointer border px-2 py-1.5 text-center transition-colors tabular-nums',
                                        tone,
                                      )}
                                        title={`${st.name} · ${cat}`}
                                      >
                                        <p className="font-semibold">
                                          {cell.alignmentScore.toFixed(0)}%
                                        </p>
                                        <p className="text-[10px] opacity-85">
                                          {cell.orderUnits} {pcsUnit}
                                          {cell.conflictCount > 0
                                            ? ` · ${cell.conflictCount}!`
                                            : ''}
                                        </p>
                                      </button>
                                    </td>
                                  );
                                })}
                              </tr>
                            ))}
                          </tbody>
                          <tfoot>
                            <tr className="border-t-2 border-[#B68D4C] bg-[#EDE3D2] font-semibold text-[#1B2A4A] tabular-nums">
                              <td className="py-2.5 pr-3">
                                {lang === 'en'
                                  ? `TOTAL (${auditAnalysis.storeList.length} stores)`
                                  : `TOTALE (${auditAnalysis.storeList.length} negozi)`}
                              </td>
                              {auditAnalysis.categoryList.map((cat) => {
                                const cells = auditAnalysis.matrixCells.filter(
                                  (c) => c.categoriaMerceologica === cat,
                                );
                                if (cells.length === 0) {
                                  return (
                                    <td
                                      key={`tot-${cat}`}
                                      className="py-2.5 px-2 text-center text-muted-foreground"
                                    >
                                      —
                                    </td>
                                  );
                                }
                                const sumUnits = cells.reduce(
                                  (s, c) => s + c.orderUnits,
                                  0,
                                );
                                const avgScore =
                                  cells.reduce(
                                    (s, c) => s + c.alignmentScore,
                                    0,
                                  ) / cells.length;
                                return (
                                  <td
                                    key={`tot-${cat}`}
                                    className="py-2.5 px-1.5 text-center"
                                  >
                                    <p>{avgScore.toFixed(0)}%</p>
                                    <p className="text-[10px] font-normal">
                                      {sumUnits.toLocaleString(numLocale)}{' '}
                                      {pcsUnit}
                                    </p>
                                  </td>
                                );
                              })}
                            </tr>
                          </tfoot>
                        </table>
                      </div>
                    )}
                  </div>

                  {/* Alert Anomalie Anagrafica / Stock */}
                  <div className="border border-border bg-card p-5 lg:col-span-4">
                    <div className="flex items-center gap-2 border-b border-border pb-3">
                      <ShieldAlert className="h-4 w-4 text-[#B45309]" />
                      <div>
                        <p className="eyebrow">{t.secD.anomaliesTitle}</p>
                        <p className="text-xs text-muted-foreground">
                          {t.secD.anomaliesCount(auditAnalysis.anomalies.length)}
                        </p>
                      </div>
                    </div>

                    {auditAnalysis.mode === 'standalone' ? (
                      <p className="mt-4 text-xs text-muted-foreground">
                        {t.secD.anomaliesStandalone}
                      </p>
                    ) : auditAnalysis.anomalies.length === 0 ? (
                      <div className="mt-4 border border-emerald-300 bg-emerald-50/60 p-3 text-xs text-emerald-900">
                        {t.secD.anomaliesNone}
                      </div>
                    ) : (
                      <div className="mt-3 max-h-[380px] space-y-2.5 overflow-y-auto pr-1">
                        {auditAnalysis.anomalies.map((an) => (
                          <div
                            key={an.id}
                            className={cn(
                              'border p-3 text-xs',
                              an.severity === 'critical'
                                ? 'border-red-300 bg-red-50/75 text-red-900'
                                : 'border-amber-300 bg-amber-50/75 text-amber-900',
                            )}
                          >
                            <div className="flex items-center justify-between gap-2 font-semibold">
                              <span>
                                {an.kind === 'transfer'
                                  ? t.secD.anomKindTransfer
                                  : an.kind === 'verifica_stock'
                                    ? t.secD.anomKindStock
                                    : t.secD.anomKindMicro}
                              </span>
                              <span className="tabular-nums text-[11px] opacity-80">
                                {an.codiceNegozio}
                              </span>
                            </div>
                            <p className="mt-1 opacity-90">{an.message}</p>
                          </div>
                        ))}
                      </div>
                    )}
                  </div>
                </div>
              )}

            {/* ======== SUB-VISTA 2: VISTA OPERATIVA (BUYER) ======== */}
            {auditSubView === 'buyer' && (
              <div className="space-y-6">
                {/* Buyer Filter Strip */}
                <div className="border border-border bg-card p-4">
                  <div className="grid gap-3 sm:grid-cols-2 lg:grid-cols-4">
                    <label className="text-xs">
                      <span className="eyebrow block mb-1">
                        {t.secD.filterStore}
                      </span>
                      <select
                        value={effectiveAuditStore}
                        onChange={(e) => setAuditFilterStore(e.target.value)}
                        className="h-9 w-full border border-input bg-background px-2.5 text-xs"
                      >
                        <option value="all">
                          {t.secD.filterAllStores(
                            auditAnalysis.storeList.length,
                          )}
                        </option>
                        {auditAnalysis.storeList.map((s) => (
                          <option key={s.code} value={s.code}>
                            {s.name} ({s.code})
                          </option>
                        ))}
                      </select>
                    </label>

                    <label className="text-xs">
                      <span className="eyebrow block mb-1">
                        {t.secD.filterCat}
                      </span>
                      <select
                        value={effectiveAuditCat}
                        onChange={(e) => setAuditFilterCategory(e.target.value)}
                        className="h-9 w-full border border-input bg-background px-2.5 text-xs"
                      >
                        <option value="all">{t.secD.filterAllCats}</option>
                        {auditAnalysis.categoryList.map((cat) => (
                          <option key={cat} value={cat}>
                            {cat}
                          </option>
                        ))}
                      </select>
                    </label>

                    <label className="text-xs">
                      <span className="eyebrow block mb-1">
                        {t.secD.filterScale}
                      </span>
                      <select
                        value={effectiveAuditScale}
                        onChange={(e) => setAuditFilterScale(e.target.value)}
                        className="h-9 w-full border border-input bg-background px-2.5 text-xs"
                      >
                        <option value="all">{t.secD.filterAllScales}</option>
                        {auditAnalysis.scaleList.map((sc) => (
                          <option key={sc} value={sc}>
                            {sc}
                          </option>
                        ))}
                      </select>
                    </label>

                    <label className="text-xs">
                      <span className="eyebrow block mb-1">
                        {t.secD.filterStatus}
                      </span>
                      <select
                        value={auditFilterStatus}
                        onChange={(e) =>
                          setAuditFilterStatus(
                            e.target.value as typeof auditFilterStatus,
                          )
                        }
                        className="h-9 w-full border border-input bg-background px-2.5 text-xs"
                      >
                        <option value="all">
                          {t.secD.filterAllStates(auditAnalysis.rows.length)}
                        </option>
                        <option value="conflict">
                          {t.secD.filterOnlyConflicts(
                            auditAnalysis.kpis.conflictCount,
                          )}
                        </option>
                        <option value="sovra_ordinato">
                          {t.secD.filterOver}
                        </option>
                        <option value="sotto_ordinato">
                          {t.secD.filterUnder}
                        </option>
                        <option value="allineato">
                          {t.secD.filterAligned}
                        </option>
                      </select>
                    </label>
                  </div>
                </div>

                {/* 3-Series Comparison Chart */}
                <div className="border border-border bg-card p-5">
                  <div className="mb-4 flex flex-wrap items-baseline justify-between gap-2">
                    <div>
                      <h2 className="font-display text-2xl text-[#1B2A4A]">
                        {t.secD.chart3Title}
                      </h2>
                      <p className="text-xs text-muted-foreground">
                        {t.secD.chart3Selection}{' '}
                        <span className="font-medium text-foreground">
                          {auditChartSlice.label}
                        </span>
                      </p>
                    </div>
                    <p className="text-xs font-medium text-muted-foreground tabular-nums">
                      {t.secD.chart3Summary(
                        auditChartSlice.orderUnits.toLocaleString(numLocale),
                        auditChartSlice.alignmentScore,
                      )}
                    </p>
                  </div>

                  {auditChartSlice.data.length === 0 ? (
                    <p className="py-16 text-center text-xs text-muted-foreground">
                      {t.secD.chart3Empty}
                    </p>
                  ) : (
                    <div className="h-[320px] w-full">
                      <ResponsiveContainer width="100%" height={320}>
                        <ComposedChart
                          data={auditChartSlice.data}
                          margin={{top: 10, right: 16, left: -12, bottom: 5}}
                        >
                          <CartesianGrid strokeDasharray="3 3" stroke="#E5DDD0" />
                          <XAxis
                            dataKey="taglia"
                            tick={{fontSize: 11, fill: CHARCOAL}}
                          />
                          <YAxis
                            tickFormatter={(v) => `${v}%`}
                            tick={{fontSize: 11, fill: CHARCOAL}}
                          />
                          <Tooltip
                            formatter={(value: unknown, name: unknown) => [
                              `${Number(value ?? 0).toFixed(1)}%`,
                              String(name ?? ''),
                            ]}
                            labelFormatter={(l) =>
                              t.secA.tooltipSize(String(l ?? ''))
                            }
                            contentStyle={{
                              backgroundColor: '#FDFCF9',
                              border: '1px solid #D9CFC0',
                              fontSize: '12px',
                            }}
                          />
                          <Legend wrapperStyle={{fontSize: '12px'}} />
                          <Bar
                            dataKey="quotaOrdinePct"
                            name={t.secD.seriesOrder}
                            fill={NAVY}
                            barSize={28}
                            radius={[2, 2, 0, 0]}
                          />
                          <Line
                            type="monotone"
                            dataKey="curvaConsigliataPct"
                            name={
                              auditAnalysis.mode === 'benchmark'
                                ? t.secD.seriesRecommended
                                : t.secD.seriesGaussian
                            }
                            stroke={CAMEL}
                            strokeWidth={2.5}
                            dot={{r: 4, fill: CAMEL}}
                          />
                          {auditAnalysis.mode === 'benchmark' && (
                            <Line
                              type="monotone"
                              dataKey="curvaStoricaPct"
                              name={t.secD.seriesPast}
                              stroke="#64748B"
                              strokeWidth={2}
                              strokeDasharray="5 3"
                              dot={{r: 3, fill: '#64748B'}}
                            />
                          )}
                        </ComposedChart>
                      </ResponsiveContainer>
                    </div>
                  )}
                </div>

                {/* Comparative Size Grid Table */}
                <div className="border border-border bg-card p-5 overflow-x-auto">
                  <div className="flex flex-wrap items-baseline justify-between gap-2 pb-3 border-b border-border">
                    <div>
                      <h2 className="font-display text-2xl text-[#1B2A4A]">
                        {t.secD.gridTitle(filteredAuditRows.length)}
                      </h2>
                      <p className="text-xs text-muted-foreground">
                        {t.secD.gridSub}
                      </p>
                    </div>
                  </div>

                  <table className="mt-3 w-full text-xs">
                    <thead>
                      <tr className="border-b border-border text-left text-muted-foreground">
                        <th className="py-2 pr-2 font-medium">
                          {t.secD.colStore}
                        </th>
                        <th className="py-2 px-2 font-medium">
                          {t.secD.colCategory}
                        </th>
                        <th className="py-2 px-2 font-medium">
                          {t.secD.colScale}
                        </th>
                        <th className="py-2 px-2 font-medium">
                          {t.secD.colSizeShort}
                        </th>
                        <th className="py-2 px-2 text-right font-medium">
                          {t.secD.colSellIn}
                        </th>
                        <th className="py-2 px-2 text-right font-medium">
                          {t.secD.colSellOut}
                        </th>
                        <th className="py-2 px-2 text-right font-medium">
                          {t.secD.colHistPct}
                        </th>
                        <th className="py-2 px-2 text-right font-medium">
                          {t.secD.colConsPct}
                        </th>
                        <th className="py-2 px-2 font-medium">
                          {t.secD.colBuyerAction}
                        </th>
                        <th className="py-2 px-2 text-right font-medium">
                          {t.secD.colOrdQty}
                        </th>
                        <th className="py-2 px-2 text-right font-medium">
                          {t.secD.colOrdShare}
                        </th>
                        <th className="py-2 px-2 text-right font-medium">
                          {t.secD.colDeltaPzPp}
                        </th>
                        <th className="py-2 pl-2 font-medium">
                          {t.secD.colAuditStatus}
                        </th>
                      </tr>
                    </thead>
                    <tbody>
                      {filteredAuditRows.slice(0, 160).map((r) => {
                        const badgeCls =
                          r.status === 'allineato'
                            ? 'border-emerald-300 bg-emerald-50 text-emerald-900'
                            : r.status === 'sovra_ordinato'
                              ? 'border-red-300 bg-red-50 text-red-900'
                              : 'border-amber-300 bg-amber-50 text-amber-900';
                        return (
                          <tr
                            key={r.id}
                            className={cn(
                              'border-b border-border/60 last:border-0',
                              r.conflictType !== 'none'
                                ? 'bg-red-50/45 hover:bg-red-50/75'
                                : 'hover:bg-secondary/30',
                            )}
                          >
                            <td className="py-2 pr-2">
                              <p className="font-medium text-foreground">
                                {r.nomePuntoVendita}
                              </p>
                              <p className="text-[10px] text-muted-foreground">
                                {r.codiceNegozio}
                              </p>
                            </td>
                            <td className="py-2 px-2 whitespace-nowrap">
                              {r.categoriaMerceologica}
                            </td>
                            <td className="py-2 px-2 text-[11px] text-muted-foreground whitespace-nowrap">
                              {r.scalaTaglie}
                            </td>
                            <td className="py-2 px-2 font-semibold text-[#1B2A4A] tabular-nums">
                              {r.taglia}
                            </td>
                            <td className="py-2 px-2 text-right tabular-nums">
                              {r.hasHistoricalRow
                                ? r.sellInStorico.toLocaleString(numLocale)
                                : '—'}
                            </td>
                            <td className="py-2 px-2 text-right tabular-nums">
                              {r.sellOutPct !== null
                                ? `${r.sellOutPct.toFixed(1)}%`
                                : r.hasHistoricalRow
                                  ? 'ND'
                                  : '—'}
                            </td>
                            <td className="py-2 px-2 text-right text-muted-foreground tabular-nums">
                              {r.curvaStoricaPct.toFixed(1)}%
                            </td>
                            <td className="py-2 px-2 text-right font-semibold text-[#9E7C38] tabular-nums">
                              {r.curvaConsigliataPct.toFixed(1)}%
                            </td>
                            <td className="py-2 px-2">
                              <span
                                className={cn(
                                  'text-[11px]',
                                  r.azioneBuyer
                                    .toLowerCase()
                                    .startsWith('tagliare')
                                    ? 'text-[#B91C1C]'
                                    : r.azioneBuyer
                                          .toLowerCase()
                                          .startsWith('aumentare')
                                      ? 'text-emerald-800 font-medium'
                                      : 'text-muted-foreground',
                                )}
                              >
                                {r.azioneBuyer}
                              </span>
                            </td>
                            <td className="py-2 px-2 text-right font-semibold text-[#1B2A4A] tabular-nums">
                              {r.quantitaOrdineCaricato.toLocaleString(
                                numLocale,
                              )}
                            </td>
                            <td className="py-2 px-2 text-right tabular-nums">
                              {r.quotaOrdinePct.toFixed(1)}%
                            </td>
                            <td
                              className={cn(
                                'py-2 px-2 text-right font-medium tabular-nums whitespace-nowrap',
                                r.status === 'sovra_ordinato'
                                  ? 'text-[#B91C1C]'
                                  : r.status === 'sotto_ordinato'
                                    ? 'text-amber-800'
                                    : 'text-emerald-800',
                              )}
                            >
                              {r.deltaPezzi > 0 ? '+' : ''}
                              {r.deltaPezzi} {pcsUnit} (
                              {r.scostamentoConsigliataPp > 0 ? '+' : ''}
                              {r.scostamentoConsigliataPp.toFixed(1)} pp)
                            </td>
                            <td className="py-2 pl-2">
                              <span
                                className={cn(
                                  'inline-block border px-2 py-0.5 text-[11px] font-semibold whitespace-nowrap',
                                  badgeCls,
                                )}
                              >
                                {r.suggestedAction}
                              </span>
                              {r.conflictReason && (
                                <p className="mt-1 text-[10px] font-medium text-[#B91C1C]">
                                  {r.conflictReason}
                                </p>
                              )}
                              {r.anomalyReason && (
                                <p className="mt-0.5 text-[10px] text-amber-800">
                                  {r.anomalyReason}
                                </p>
                              )}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                    {filteredAuditRows.length > 0 && (() => {
                      const sumSellIn = filteredAuditRows.reduce(
                        (s, r) => s + (r.hasHistoricalRow ? r.sellInStorico : 0),
                        0,
                      );
                      const sumOrdQty = filteredAuditRows.reduce(
                        (s, r) => s + r.quantitaOrdineCaricato,
                        0,
                      );
                      const sumDelta = filteredAuditRows.reduce(
                        (s, r) => s + r.deltaPezzi,
                        0,
                      );
                      const overCnt = filteredAuditRows.filter(
                        (r) => r.status === 'sovra_ordinato',
                      ).length;
                      const underCnt = filteredAuditRows.filter(
                        (r) => r.status === 'sotto_ordinato',
                      ).length;
                      const okCnt = filteredAuditRows.filter(
                        (r) => r.status === 'allineato',
                      ).length;
                      return (
                        <tfoot>
                          <tr className="border-t-2 border-[#B68D4C] bg-[#EDE3D2] font-semibold text-[#1B2A4A] tabular-nums">
                            <td colSpan={4} className="py-2.5 pr-2">
                              {lang === 'en'
                                ? `TOTAL (${filteredAuditRows.length} rows)`
                                : lang === 'ru'
                                  ? `ИТОГО (${filteredAuditRows.length} строк)`
                                  : `TOTALE (${filteredAuditRows.length} righe)`}
                            </td>
                            <td className="py-2.5 px-2 text-right">
                              {sumSellIn.toLocaleString(numLocale)}
                            </td>
                            <td colSpan={4} className="py-2.5 px-2" />
                            <td className="py-2.5 px-2 text-right">
                              {sumOrdQty.toLocaleString(numLocale)}
                            </td>
                            <td className="py-2.5 px-2 text-right">—</td>
                            <td className="py-2.5 px-2 text-right whitespace-nowrap">
                              {sumDelta > 0 ? '+' : ''}
                              {sumDelta} {pcsUnit}
                            </td>
                            <td className="py-2.5 pl-2 text-[11px] whitespace-nowrap">
                              {overCnt} sovra · {underCnt} sotto · {okCnt} ok
                            </td>
                          </tr>
                        </tfoot>
                      );
                    })()}
                  </table>
                  {filteredAuditRows.length > 160 && (
                    <p className="mt-3 text-center text-xs text-muted-foreground">
                      {t.secD.limitNotice(filteredAuditRows.length)}
                    </p>
                  )}
                </div>
              </div>
            )}
          </section>
        )}

        {/* Print-only Companion Summary aligned to active tab */}
        <section className="hidden print:block mt-8 border-t border-border pt-6 space-y-4">
          <h2 className="font-display text-xl text-[#1B2A4A]">
            {t.printTitle(marketLabel)}
          </h2>
          {activeTab === 'topBottom' ? (
            <div className="space-y-1 text-xs">
              <p className="font-semibold">
                {topBottomAnalysis.diagnosisTitle}
              </p>
              <p>{topBottomAnalysis.primaryActionText}</p>
            </div>
          ) : (
            <p className="text-xs">
              {t.printSummary(
                sizeAnalysis.centralBandActualPct.toFixed(1),
                sizeAnalysis.coreSizeActualPct.toFixed(1),
                sizeAnalysis.coreSizeBenchmarkPct.toFixed(1),
                colorAnalysis.carryOverPct.toFixed(1),
                colorAnalysis.fashionPct.toFixed(1),
                depthAnalysis.highRiskCount,
                depthAnalysis.totalSkus,
                cutPercent,
                formatEuro(whatIf.freedBudget),
              )}
            </p>
          )}
        </section>
      </div>
    </div>
  );
}
