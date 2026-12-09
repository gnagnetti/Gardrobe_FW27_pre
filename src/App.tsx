import {useEffect, useMemo, useRef, useState} from 'react';
import {Briefcase, Lock, LockOpen} from 'lucide-react';
import {Toaster, toast} from 'sonner';
import {GarderobeDetailModal} from './components/GarderobeDetailModal';
import {ProductManagerModal} from './components/ProductManagerModal';
import {RankingTableModal} from './components/RankingTableModal';
import {SanityCheckModal} from './components/SanityCheckModal';
import {StyleTagModal} from './components/StyleTagModal';
import {UploadOrderXlsModal} from './components/UploadOrderXlsModal';
import {
  Button,
  DropdownMenu,
  DropdownMenuContent,
  DropdownMenuItem,
  DropdownMenuLabel,
  DropdownMenuSeparator,
  DropdownMenuTrigger,
} from './components/ui/Primitives';
import {
  aggregateStyleColors,
  aggregateStyles,
  analyzeCollection,
  buildSanityReport,
  checkShareIntegrity,
  computeValueShare,
  excludeAccessories,
  filterOrders,
  getCategoryStats,
  getUniqueCountries,
  verifyStyleAggregation,
  verifyStyleColorAggregation,
} from './lib/analysis';
import {
  exportFullExcel,
  exportOrderedLooksPdf,
  exportSummaryPdf,
} from './lib/exporters';
import {DEFAULT_LOOK_PHOTOS} from './lib/defaultLookPhotos';
import {
  clearPermanentReferenceRows,
  formatEuro,
  loadPermanentReferenceRows,
  parseOrderFile,
  parseOrderXlsBatch,
  parseReferenceCsv,
  revokeEmbeddedBlobUrls,
  sanitizeImageUrl,
  savePermanentReferenceRows,
} from './lib/parsers';
import {createSampleDataset} from './lib/sampleData';
import type {
  CustomMappingMap,
  CustomMappingTarget,
  GarderobeAnalysis,
  LookAnalysis,
  LookPhotoMap,
  MarketArea,
  OrderRow,
  OrderStats,
  RefRow,
  ReportTableData,
  ReportTableRow,
} from './types/garderobe';

const MAPPINGS_STORAGE_KEY = 'garderobe.mappings.v1';
const LOOK_PHOTOS_STORAGE_KEY = 'garderobe.lookPhotos.v1';

function KpiCard({value, label}: {value: string; label: string}) {
  return (
    <div className="border border-border bg-card px-6 py-10 text-center">
      <p className="font-display text-4xl text-gold tabular-nums">{value}</p>
      <p className="eyebrow mt-2">{label}</p>
    </div>
  );
}

export default function App() {
  const [refRows, setRefRows] = useState<RefRow[]>([]);
  const [orders, setOrders] = useState<OrderRow[]>([]);
  const [orderStats, setOrderStats] = useState<OrderStats | null>(null);
  const [area, setArea] = useState<MarketArea>('all');
  const [country, setCountry] = useState<string | null>(null);
  const [selectedGarderobeGr, setSelectedGarderobeGr] = useState<string | null>(
    null,
  );
  const [sanityOpen, setSanityOpen] = useState(false);
  const [activeTable, setActiveTable] = useState<ReportTableData | null>(null);
  const [styleTagOpen, setStyleTagOpen] = useState(false);
  const [orderedLooksBusy, setOrderedLooksBusy] = useState(false);
  const [uploadOrderXlsOpen, setUploadOrderXlsOpen] = useState(false);
  const [pmOpen, setPmOpen] = useState(false);
  const [customMappings, setCustomMappings] = useState<CustomMappingMap>({});
  const [lookPhotoOverrides, setLookPhotoOverrides] = useState<LookPhotoMap>({});
  const [isSampleMode, setIsSampleMode] = useState(false);
  const [isRefLocked, setIsRefLocked] = useState(false);
  const [refLockBusy, setRefLockBusy] = useState(false);

  const csvInputRef = useRef<HTMLInputElement>(null);
  const xlsxInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    let cancelled = false;
    void loadPermanentReferenceRows().then(({locked, rows}) => {
      if (cancelled) return;
      if (locked && rows.length > 0) {
        setRefRows(rows);
        setIsRefLocked(true);
      } else if (locked && rows.length === 0) {
        void clearPermanentReferenceRows();
        setIsRefLocked(false);
      }
    });
    const savedMappings = localStorage.getItem(MAPPINGS_STORAGE_KEY);
    if (savedMappings) {
      try {
        setCustomMappings(JSON.parse(savedMappings) as CustomMappingMap);
      } catch {
        localStorage.removeItem(MAPPINGS_STORAGE_KEY);
      }
    }
    const savedLookPhotos = localStorage.getItem(LOOK_PHOTOS_STORAGE_KEY);
    if (savedLookPhotos) {
      try {
        const parsed = JSON.parse(savedLookPhotos) as LookPhotoMap;
        const cleaned: LookPhotoMap = {};
        for (const [k, v] of Object.entries(parsed)) {
          const url = sanitizeImageUrl(v);
          if (url) cleaned[k] = url;
        }
        setLookPhotoOverrides(cleaned);
      } catch {
        localStorage.removeItem(LOOK_PHOTOS_STORAGE_KEY);
      }
    }
    return () => {
      cancelled = true;
    };
  }, []);

  const persistMappings = (next: CustomMappingMap) => {
    setCustomMappings(next);
    try {
      localStorage.setItem(MAPPINGS_STORAGE_KEY, JSON.stringify(next));
    } catch {
      // ignore storage quota errors
    }
  };

  const persistLookPhotos = (next: LookPhotoMap) => {
    setLookPhotoOverrides(next);
    try {
      localStorage.setItem(LOOK_PHOTOS_STORAGE_KEY, JSON.stringify(next));
    } catch {
      // ignore storage quota errors
    }
  };

  const filteredOrders = useMemo(
    () => filterOrders(orders, area, country),
    [orders, area, country],
  );

  const activeLookPhotoFallbacks = useMemo(
    () => (isSampleMode ? {} : DEFAULT_LOOK_PHOTOS),
    [isSampleMode],
  );

  const analysis = useMemo(
    () =>
      analyzeCollection(
        refRows,
        filteredOrders,
        customMappings,
        lookPhotoOverrides,
        activeLookPhotoFallbacks,
      ),
    [
      refRows,
      filteredOrders,
      customMappings,
      lookPhotoOverrides,
      activeLookPhotoFallbacks,
    ],
  );

  const selectedGarderobe = useMemo(
    () =>
      selectedGarderobeGr
        ? (analysis.garderobes.find((g) => g.gr === selectedGarderobeGr) ?? null)
        : null,
    [analysis.garderobes, selectedGarderobeGr],
  );

  const uniqueCountries = useMemo(() => getUniqueCountries(orders), [orders]);

  const loadedRetailers = useMemo(() => {
    const names = new Set<string>();
    for (const o of orders) {
      const r = o.retailer?.trim();
      if (r && r !== '—') names.add(r);
    }
    return [...names].sort((a, b) => a.localeCompare(b));
  }, [orders]);

  const loadedRetailersSummary = useMemo(() => {
    if (orders.length === 0) return '';
    if (loadedRetailers.length > 8) return 'More than 8 orders';
    if (loadedRetailers.length === 1) return `Customer: ${loadedRetailers[0]}`;
    if (loadedRetailers.length > 1) {
      return `Customers: ${loadedRetailers.join(' · ')}`;
    }
    return '';
  }, [orders.length, loadedRetailers]);

  const countryOptions = useMemo(() => {
    const list = [...uniqueCountries];
    const russiaIdx = list.findIndex((c) => c.toLowerCase() === 'russia');
    const serbiaIdx = list.findIndex((c) => c.toLowerCase() === 'serbia');
    if (russiaIdx === -1) {
      if (serbiaIdx === -1) list.push('Russia + Bosco');
      else list.splice(serbiaIdx, 0, 'Russia + Bosco');
    } else {
      list.splice(russiaIdx + 1, 0, 'Russia + Bosco');
    }
    return list;
  }, [uniqueCountries]);

  const marketSharePct = useMemo(
    () => computeValueShare(filteredOrders, orders),
    [filteredOrders, orders],
  );

  useEffect(() => {
    if (orders.length) checkShareIntegrity(orders);
  }, [orders]);

  const sanityReport = useMemo(
    () =>
      orderStats
        ? buildSanityReport(
            orders,
            orderStats,
            analyzeCollection(
              refRows,
              orders,
              customMappings,
              lookPhotoOverrides,
              activeLookPhotoFallbacks,
            ),
          )
        : null,
    [
      orders,
      orderStats,
      refRows,
      customMappings,
      lookPhotoOverrides,
      activeLookPhotoFallbacks,
    ],
  );

  const marketLabel =
    country ||
    (area === 'russia_cis'
      ? 'Russia & CIS (incl. Italy)'
      : area === 'row'
        ? 'Rest of World'
        : 'All markets');

  async function handleCsvUpload(file: File) {
    if (isRefLocked) {
      toast.info(
        'Reference database bloccato. Deseleziona il lucchetto per cancellare i dati e caricarne altri.',
      );
      return;
    }

    let parsed: RefRow[];
    try {
      parsed = parseReferenceCsv(await file.text());
    } catch (err) {
      console.error(err);
      toast.error(
        'Could not read this CSV. Expected a ";" separated collection index.',
      );
      return;
    }

    if (parsed.length === 0) {
      toast.error(
        'No valid reference rows found in this CSV. Expected ";" separated columns (Modello, Look, Garderobe).',
      );
      return;
    }

    setIsSampleMode(false);
    setSelectedGarderobeGr(null);
    setActiveTable(null);
    setRefRows(parsed);
    toast.success(
      `Reference database loaded — ${parsed.length} rows. Premi il lucchetto per salvarlo permanentemente.`,
    );
  }

  async function handleToggleRefLock() {
    if (refLockBusy) return;
    setRefLockBusy(true);
    try {
      if (isRefLocked) {
        await clearPermanentReferenceRows();
        setIsRefLocked(false);
        setRefRows([]);
        setSelectedGarderobeGr(null);
        setActiveTable(null);
        setIsSampleMode(false);
        toast.info(
          'Reference database sbloccato e cancellato. Puoi caricarne altri.',
        );
        return;
      }

      if (refRows.length === 0) {
        toast.info(
          'Carica prima un Reference Database (.csv) per salvarlo permanentemente.',
        );
        return;
      }

      const saved = await savePermanentReferenceRows(refRows);
      if (!saved) {
        toast.error(
          'Impossibile salvare permanentemente il Reference Database su questo dispositivo.',
        );
        return;
      }
      setIsRefLocked(true);
      toast.success(
        `Reference database salvato permanentemente (${refRows.length} righe) e bloccato.`,
      );
    } finally {
      setRefLockBusy(false);
    }
  }

  async function handleOrderUpload(file: File) {
    let parsed: {rows: OrderRow[]; stats: OrderStats};
    try {
      parsed = await parseOrderFile(file);
    } catch (err) {
      console.error(err);
      toast.error('Could not read this order file (.xlsx, .xls, .csv, or .pdf).');
      return;
    }

    if (parsed.rows.length === 0) {
      toast.error('No valid order rows with positive units found in this file.');
      return;
    }

    setIsSampleMode(false);
    setSelectedGarderobeGr(null);
    setActiveTable(null);
    setOrders(parsed.rows);
    setOrderStats(parsed.stats);
    setArea('all');
    setCountry(null);
    const loadedClients = Array.from(
      new Set(
        parsed.rows
          .map((r) => r.retailer?.trim())
          .filter((r): r is string => Boolean(r) && r !== '—'),
      ),
    );
    const clientNotice = loadedClients.length
      ? ` · Customer: ${loadedClients.join(', ')}`
      : '';
    toast.success(
      `Order loaded — ${parsed.rows.length} rows, ${parsed.stats.fileUnits} pcs${clientNotice}.`,
    );
  }

  async function handleOrderXlsBatchImport(
    files: File[],
    options?: {customerName?: string; overrideCustomerName?: boolean},
  ) {
    const merged = await parseOrderXlsBatch(files, options);
    setIsSampleMode(false);
    setSelectedGarderobeGr(null);
    setActiveTable(null);
    setOrders(merged.rows);
    setOrderStats(merged.stats);
    setArea('all');
    setCountry(null);
    const retailerInfo = merged.retailers.length
      ? ` · ${merged.retailers.join(', ')}`
      : '';
    const refNotice =
      refRows.length === 0
        ? ' Upload Reference Database (.csv) to complete matching.'
        : '';
    toast.success(
      `${merged.fileCount} Order xls ${merged.fileCount === 1 ? 'file' : 'files'} imported — ${merged.rows.length} rows, ${merged.stats.fileUnits} pcs (${formatEuro(merged.stats.fileValue)})${retailerInfo}.${refNotice}`,
    );
  }

  function handleLoadSample() {
    revokeEmbeddedBlobUrls();
    const sample = createSampleDataset();
    setIsSampleMode(true);
    setSelectedGarderobeGr(null);
    setActiveTable(null);
    if (!isRefLocked || refRows.length === 0) {
      setRefRows(sample.refRows);
    }
    setOrders(sample.orders);
    setOrderStats(sample.stats);
    setArea('all');
    setCountry(null);
    toast.success(
      isRefLocked && refRows.length > 0
        ? `Sample orders loaded — ${sample.stats.fileUnits} pcs (locked Reference database kept).`
        : `Sample collection loaded — ${sample.refRows.length} index rows, ${sample.stats.fileUnits} pcs.`,
    );
  }

  const hasData = refRows.length > 0 && orders.length > 0;

  const getLookPhoto = (look: LookAnalysis) =>
    look.fotolook ||
    look.lookPhoto ||
    look.items.find((i) => i.matched && i.ref.photo)?.ref.photo ||
    look.items.find((i) => i.ref.photo)?.ref.photo ||
    '';

  const getGarderobePhoto = (gr: GarderobeAnalysis) =>
    gr.looks.map(getLookPhoto).find(Boolean) ?? '';

  const getOrderPhoto = (rows: OrderRow[]) =>
    rows.find((r) => r.image)?.image ?? '';

  const primaryReports: Array<{label: string; build: () => ReportTableData}> = [
    {
      label: 'Top by Category',
      build: () => {
        const cats = getCategoryStats(filteredOrders);
        return {
          title: 'Top by Category',
          columns: ['Category', 'Units', 'Value'],
          rows: [
            ...cats.map((cat) => ({
              id: `cat-${cat.name}`,
              image: getOrderPhoto(
                filteredOrders.filter(
                  (r) => `${r.category} · ${r.subcategory}` === cat.name,
                ),
              ),
              cells: [cat.name, cat.units, formatEuro(cat.value)],
            })),
            {
              id: 'cat-total',
              image: '',
              variant: 'total' as const,
              cells: [
                `TOTAL (${cats.length})`,
                cats.reduce((s, c) => s + c.units, 0),
                formatEuro(cats.reduce((s, c) => s + c.value, 0)),
              ],
            },
          ],
        };
      },
    },
    {
      label: 'Top Purchased Looks',
      build: () => {
        const topLooks = [...analysis.looks]
          .sort((a, b) => b.units - a.units)
          .slice(0, 50);
        return {
          title: 'Top Purchased Looks',
          columns: ['Look', 'Garderobe', 'Completeness', 'Units', 'Value'],
          rows: [
            ...topLooks.map((look) => ({
              id: `look-${look.look}`,
              image: getLookPhoto(look),
              cells: [
                `Look ${look.look}`,
                `GR ${look.gr}`,
                `${look.completeness.toFixed(0)}%`,
                look.units,
                formatEuro(look.value),
              ],
            })),
            {
              id: 'look-total',
              image: '',
              variant: 'total' as const,
              cells: [
                `TOTAL COLLECTION (${analysis.looks.length})`,
                `${analysis.garderobes.length} GR`,
                `${analysis.overallCompleteness.toFixed(1)}%`,
                analysis.looks.reduce((s, l) => s + l.units, 0),
                formatEuro(analysis.looks.reduce((s, l) => s + l.value, 0)),
              ],
            },
          ],
        };
      },
    },
    {
      label: 'Top Garderobes by Quantity',
      build: () => {
        const sortedGr = [...analysis.garderobes].sort((a, b) => b.units - a.units);
        const totalGrLooks = sortedGr.reduce((s, g) => s + g.looks.length, 0);
        const totalGrComplete = sortedGr.reduce((s, g) => s + g.completeLooks, 0);
        const overallComp =
          totalGrLooks > 0 ? (totalGrComplete / totalGrLooks) * 100 : 0;
        return {
          title: 'Top Garderobes by Quantity',
          columns: [
            'Garderobe',
            'Complete looks',
            'Completeness',
            'Units',
            'Value',
          ],
          rows: [
            ...sortedGr.map((gr) => ({
              id: `gr-${gr.gr}`,
              image: getGarderobePhoto(gr),
              cells: [
                `GR ${gr.gr}`,
                `${gr.completeLooks}/${gr.looks.length}`,
                `${gr.completeness.toFixed(1)}%`,
                gr.units,
                formatEuro(gr.value),
              ],
            })),
            {
              id: 'gr-total',
              image: '',
              variant: 'total' as const,
              cells: [
                `TOTAL (${sortedGr.length} GR)`,
                `${totalGrComplete}/${totalGrLooks}`,
                `${overallComp.toFixed(1)}%`,
                sortedGr.reduce((s, g) => s + g.units, 0),
                formatEuro(sortedGr.reduce((s, g) => s + g.value, 0)),
              ],
            },
          ],
        };
      },
    },
    {
      label: 'By Country / Area',
      build: () => {
        const byCountry = new Map<string, OrderRow[]>();
        for (const row of filteredOrders) {
          const arr = byCountry.get(row.country) ?? [];
          arr.push(row);
          byCountry.set(row.country, arr);
        }
        const countryRows = [...byCountry.entries()]
          .map(([name, rows]) => ({
            id: `country-${name}`,
            image: getOrderPhoto(rows),
            units: rows.reduce((s, r) => s + r.units, 0),
            cells: [
              name,
              new Set(rows.map((r) => r.retailer)).size,
              rows.reduce((s, r) => s + r.units, 0),
              formatEuro(rows.reduce((s, r) => s + r.value, 0)),
            ],
          }))
          .sort((a, b) => b.units - a.units)
          .map(({id, image, cells}) => ({id, image, cells}));
        return {
          title: 'By Country / Area',
          columns: ['Country', 'Retailers', 'Units', 'Value'],
          rows: [
            ...countryRows,
            {
              id: 'country-total',
              image: '',
              variant: 'total' as const,
              cells: [
                `TOTAL (${countryRows.length})`,
                new Set(filteredOrders.map((r) => r.retailer)).size,
                filteredOrders.reduce((s, r) => s + r.units, 0),
                formatEuro(filteredOrders.reduce((s, r) => s + r.value, 0)),
              ],
            },
          ],
        };
      },
    },
  ];

  const apparelOrders = useMemo(
    () => excludeAccessories(filteredOrders, refRows),
    [filteredOrders, refRows],
  );

  const styleStats = useMemo(
    () => aggregateStyles(apparelOrders, refRows),
    [apparelOrders, refRows],
  );

  useEffect(() => {
    if (apparelOrders.length) {
      verifyStyleAggregation(apparelOrders, styleStats);
    }
  }, [apparelOrders, styleStats]);

  const styleColorStats = useMemo(
    () => aggregateStyleColors(filteredOrders, refRows),
    [filteredOrders, refRows],
  );

  useEffect(() => {
    if (filteredOrders.length) {
      verifyStyleColorAggregation(filteredOrders, styleColorStats);
    }
  }, [filteredOrders, styleColorStats]);

  const styleColumns = [
    '#',
    'Style Name',
    'GR',
    'Units',
    'Total Value (€)',
    '% Share',
  ];

  const buildTotalRow = (
    id: string,
    label: string,
    items: Array<{units: number; value: number}>,
  ): ReportTableRow => ({
    id,
    image: '',
    variant: 'total',
    cells: [
      '',
      label,
      '',
      items.reduce((s, i) => s + i.units, 0),
      formatEuro(items.reduce((s, i) => s + i.value, 0)),
      '100.0%',
    ],
  });

  const buildStyleReport = (
    title: string,
    sortBy: 'units' | 'value',
  ): ReportTableData => {
    const sorted = [...styleStats].sort((a, b) => b[sortBy] - a[sortBy]);
    const top = sorted.slice(0, 30);
    const worstCount = Math.max(0, Math.min(5, sorted.length - top.length));
    const bottom = worstCount > 0 ? sorted.slice(-worstCount) : [];

    const toRow = (
      item: (typeof styleStats)[number],
      rank: number,
    ): ReportTableRow => ({
      id: `style-${sortBy}-${rank}-${item.styleName}`,
      image: item.image,
      cells: [
        rank,
        item.styleName,
        `GR ${item.gr}`,
        item.units,
        formatEuro(item.value),
        `${item.share.toFixed(1)}%`,
      ],
    });

    return {
      title,
      columns: styleColumns,
      rows: [
        ...top.map((item, idx) => toRow(item, idx + 1)),
        ...(bottom.length
          ? [
              {
                id: `style-${sortBy}-sep`,
                image: '',
                variant: 'separator' as const,
                cells: [`Bottom ${bottom.length} — lowest performers`],
              },
              ...bottom.map((item, idx) =>
                toRow(item, sorted.length - bottom.length + idx + 1),
              ),
            ]
          : []),
        buildTotalRow(`style-${sortBy}-total`, 'TOTAL COLLECTION', styleStats),
      ],
    };
  };

  const secondaryReports: Array<{label: string; build: () => ReportTableData}> =
    [
      {
        label: 'Best and Worst Look by pcs',
        build: () => {
          const sorted = [...analysis.looks].sort((a, b) => b.units - a.units);
          const best = sorted.slice(0, 30);
          const worstCount = Math.max(0, Math.min(5, sorted.length - best.length));
          const worst = worstCount > 0 ? sorted.slice(-worstCount) : [];
          return {
            title: 'Best and Worst Look by pcs',
            columns: ['Rank', 'Look', 'Garderobe', 'Units', 'Value'],
            rows: [
              ...best.map((look, idx) => ({
                id: `bw-pcs-best-${idx}-${look.look}`,
                image: getLookPhoto(look),
                cells: [
                  `Best ${idx + 1}`,
                  `Look ${look.look}`,
                  `GR ${look.gr}`,
                  look.units,
                  formatEuro(look.value),
                ],
              })),
              ...(worst.length
                ? [
                    {
                      id: 'bw-pcs-sep',
                      image: '',
                      variant: 'separator' as const,
                      cells: [`Bottom ${worst.length} — lowest performers`],
                    },
                    ...worst.map((look, idx) => ({
                      id: `bw-pcs-worst-${idx}-${look.look}`,
                      image: getLookPhoto(look),
                      cells: [
                        `Worst ${worst.length - idx}`,
                        `Look ${look.look}`,
                        `GR ${look.gr}`,
                        look.units,
                        formatEuro(look.value),
                      ],
                    })),
                  ]
                : []),
              {
                id: 'bw-pcs-total',
                image: '',
                variant: 'total' as const,
                cells: [
                  'TOTAL',
                  `${analysis.looks.length} looks`,
                  `${analysis.garderobes.length} GR`,
                  analysis.looks.reduce((s, l) => s + l.units, 0),
                  formatEuro(analysis.looks.reduce((s, l) => s + l.value, 0)),
                ],
              },
            ],
          };
        },
      },
      {
        label: 'Best and Worst Look by value',
        build: () => {
          const sorted = [...analysis.looks].sort((a, b) => b.value - a.value);
          const best = sorted.slice(0, 30);
          const worstCount = Math.max(0, Math.min(5, sorted.length - best.length));
          const worst = worstCount > 0 ? sorted.slice(-worstCount) : [];
          return {
            title: 'Best and Worst Look by value',
            columns: ['Rank', 'Look', 'Garderobe', 'Value', 'Units'],
            rows: [
              ...best.map((look, idx) => ({
                id: `bw-val-best-${idx}-${look.look}`,
                image: getLookPhoto(look),
                cells: [
                  `Best ${idx + 1}`,
                  `Look ${look.look}`,
                  `GR ${look.gr}`,
                  formatEuro(look.value),
                  look.units,
                ],
              })),
              ...(worst.length
                ? [
                    {
                      id: 'bw-val-sep',
                      image: '',
                      variant: 'separator' as const,
                      cells: [`Bottom ${worst.length} — lowest performers`],
                    },
                    ...worst.map((look, idx) => ({
                      id: `bw-val-worst-${idx}-${look.look}`,
                      image: getLookPhoto(look),
                      cells: [
                        `Worst ${worst.length - idx}`,
                        `Look ${look.look}`,
                        `GR ${look.gr}`,
                        formatEuro(look.value),
                        look.units,
                      ],
                    })),
                  ]
                : []),
              {
                id: 'bw-val-total',
                image: '',
                variant: 'total' as const,
                cells: [
                  'TOTAL',
                  `${analysis.looks.length} looks`,
                  `${analysis.garderobes.length} GR`,
                  formatEuro(analysis.looks.reduce((s, l) => s + l.value, 0)),
                  analysis.looks.reduce((s, l) => s + l.units, 0),
                ],
              },
            ],
          };
        },
      },
      {
        label: 'Best and Worst Style by pcs',
        build: () => buildStyleReport('Best and Worst Style by pcs', 'units'),
      },
      {
        label: 'Best and Worst Style by value',
        build: () => buildStyleReport('Best and Worst Style by value', 'value'),
      },
      {
        label: 'Collection Style Color Analysis',
        build: () => ({
          title: 'Collection Style Color Analysis',
          columns: [
            '#',
            'Style Name / Color',
            'GR',
            'Units',
            'Total Value (€)',
            '% Share',
          ],
          rows: [
            ...styleColorStats.map((item, idx) => ({
              id: `sc-${idx}-${item.styleName}-${item.colorName}`,
              image: item.image,
              cells: [
                idx + 1,
                item.label,
                `GR ${item.gr}`,
                item.units,
                formatEuro(item.value),
                `${item.share.toFixed(1)}%`,
              ],
            })),
            buildTotalRow('sc-total', 'TOTAL COLLECTION', styleColorStats),
          ],
        }),
      },
    ];

  return (
    <main className="min-h-screen bg-background">
      <Toaster position="bottom-right" richColors />

      <input
        ref={csvInputRef}
        type="file"
        accept=".csv"
        hidden
        onChange={(e) => {
          const file = e.target.files?.[0];
          if (file) void handleCsvUpload(file);
          e.target.value = '';
        }}
      />
      <input
        ref={xlsxInputRef}
        type="file"
        accept=".xlsx,.xls,.csv,.pdf"
        hidden
        onChange={(e) => {
          const file = e.target.files?.[0];
          if (file) void handleOrderUpload(file);
          e.target.value = '';
        }}
      />

      <header
        className={`mx-auto max-w-6xl px-6 pb-10 pt-16 text-center ${pmOpen ? 'no-print' : ''}`}
      >
        <p className="eyebrow">Collection Intelligence</p>
        <h1 className="mt-4 font-display text-6xl tracking-tight md:text-7xl">
          Garderobe
        </h1>
        {loadedRetailersSummary && (
          <p className="mx-auto mt-3 max-w-2xl text-xs font-medium tracking-[0.18em] uppercase text-gold">
            {loadedRetailersSummary}
          </p>
        )}
        <div className="mx-auto my-6 h-px w-64 bg-gold" />
        <p className="mx-auto max-w-xl text-muted-foreground">
          Cross-reference your collection index with a buyer order to reveal
          complete looks, missing pieces and the garderobes that sell.
        </p>

        <div className="mt-8 flex flex-wrap justify-center gap-3">
          <div className="inline-flex items-center gap-1.5">
            <Button
              variant="outline"
              disabled={isRefLocked}
              onClick={() => csvInputRef.current?.click()}
              title={
                isRefLocked
                  ? 'Reference Database bloccato. Deseleziona il lucchetto per caricarne altri.'
                  : undefined
              }
            >
              Upload Reference Database (.csv)
            </Button>
            <Button
              type="button"
              variant={isRefLocked ? 'default' : 'outline'}
              aria-pressed={isRefLocked}
              aria-label={
                isRefLocked
                  ? 'Sblocca e cancella Reference Database salvato'
                  : 'Blocca e salva permanentemente Reference Database'
              }
              title={
                isRefLocked
                  ? 'Salvato permanentemente — deseleziona per cancellare i dati caricati e caricarne altri'
                  : 'Salva permanentemente e blocca Reference Database'
              }
              disabled={refLockBusy}
              className="w-9 px-0"
              onClick={() => void handleToggleRefLock()}
            >
              {isRefLocked ? <Lock /> : <LockOpen />}
            </Button>
          </div>
          <Button onClick={() => xlsxInputRef.current?.click()}>
            Upload Production
          </Button>
          <Button
            variant="outline"
            className="border-gold/70 hover:border-gold"
            onClick={() => setUploadOrderXlsOpen(true)}
          >
            Upload Order xls
          </Button>
        </div>

        <p className="mt-3 text-sm text-muted-foreground">
          {refRows.length
            ? isRefLocked
              ? `Reference database locked & saved permanently — ${refRows.length} rows.`
              : `Reference database loaded — ${refRows.length} rows (click lock to save permanently).`
            : 'No reference database yet.'}
        </p>

        {hasData && (
          <div className="mt-6 flex flex-wrap justify-center gap-3">
            <Button
              variant="outline"
              size="sm"
              onClick={() => setSanityOpen(true)}
            >
              Sanity Check
            </Button>

            <DropdownMenu>
              <DropdownMenuTrigger asChild>
                <Button variant="outline" size="sm">
                  Area Manager: {marketLabel}
                </Button>
              </DropdownMenuTrigger>
              <DropdownMenuContent className="max-h-96 overflow-y-auto">
                <DropdownMenuLabel>Area</DropdownMenuLabel>
                <DropdownMenuItem
                  onClick={() => {
                    setArea('all');
                    setCountry(null);
                  }}
                >
                  All markets
                </DropdownMenuItem>
                <DropdownMenuItem
                  onClick={() => {
                    setArea('russia_cis');
                    setCountry(null);
                  }}
                >
                  Russia &amp; CIS (incl. Italy)
                </DropdownMenuItem>
                <DropdownMenuItem
                  onClick={() => {
                    setArea('row');
                    setCountry(null);
                  }}
                >
                  Rest of World
                </DropdownMenuItem>
                <DropdownMenuSeparator />
                <DropdownMenuLabel>Country</DropdownMenuLabel>
                {countryOptions.map((item) => (
                  <DropdownMenuItem
                    key={item}
                    onClick={() => {
                      setArea('all');
                      setCountry(item);
                    }}
                  >
                    {item}
                  </DropdownMenuItem>
                ))}
              </DropdownMenuContent>
            </DropdownMenu>

            <Button
              variant="outline"
              size="sm"
              onClick={() => {
                toast.info('Generating PDF with images…');
                exportSummaryPdf(
                  analysis,
                  {
                    title: 'Collection Summary',
                    subtitle: `Market: ${marketLabel}`,
                  },
                  orderStats,
                )
                  .then((res) => {
                    toast.success(
                      `${res.filename} — ${res.scopeUnits.toLocaleString('it-IT')} pcs · ${formatEuro(res.scopeValue)}${res.identical ? ' (IDENTICAL to attached files)' : ` (Attached files: ${res.attachedUnits.toLocaleString('it-IT')} pcs · ${formatEuro(res.attachedValue)})`}.`,
                    );
                  })
                  .catch((err) => {
                    console.error(err);
                    toast.error('Could not generate Summary PDF.');
                  });
              }}
            >
              Summary PDF
            </Button>

            <Button
              variant="outline"
              size="sm"
              onClick={() => {
                toast.info('Building workbook…');
                exportFullExcel(
                  analysis,
                  filteredOrders,
                  'garderobe-analysis.xlsx',
                  refRows,
                  orderStats,
                )
                  .then((res) => {
                    toast.success(
                      `${res.filename} — ${res.orderUnits.toLocaleString('it-IT')} pcs · ${formatEuro(res.orderValue)}${res.identical ? ' (IDENTICAL to attached files)' : ` (Attached files: ${res.attachedUnits.toLocaleString('it-IT')} pcs · ${formatEuro(res.attachedValue)})`}.`,
                    );
                  })
                  .catch((err) => {
                    console.error(err);
                    toast.error('Could not generate Excel workbook.');
                  });
              }}
            >
              Full Excel
            </Button>

            <Button
              size="sm"
              className="border border-[#1B2A4A] bg-[#1B2A4A] text-[#FBF9F5] hover:bg-[#13203B]"
              onClick={() => setPmOpen(true)}
            >
              <Briefcase className="h-3.5 w-3.5" />
              Product Manager
            </Button>
          </div>
        )}
      </header>

      {hasData ? (
        <div
          className={`mx-auto max-w-6xl px-6 pb-24 ${pmOpen ? 'no-print' : ''}`}
        >
          <h2 className="mb-6 text-center font-display text-3xl tracking-[0.2em]">
            {analysis.retailers} RETAILERS{' '}
            <span className="text-gold tabular-nums">
              ({marketSharePct.toFixed(marketSharePct >= 99.995 ? 0 : 1)}% of
              total value)
            </span>
          </h2>

          <div className="grid gap-4 md:grid-cols-3">
            <KpiCard
              value={`${analysis.overallCompleteness.toFixed(1)}%`}
              label="Overall completion"
            />
            <KpiCard
              value={String(analysis.completeLooks)}
              label="Complete looks"
            />
            <div className="border border-border bg-card px-6 py-8 text-center">
              <p className="font-display text-3xl text-gold tabular-nums">
                {analysis.units.toLocaleString('it-IT')} pcs
              </p>
              <p className="eyebrow mt-1">Units in scope</p>
              <div className="my-4 h-px bg-border" />
              <p className="font-display text-3xl text-gold tabular-nums">
                {formatEuro(analysis.value)}
              </p>
              <p className="eyebrow mt-1">Wholesale value</p>
            </div>
          </div>

          <div className="mt-6 flex flex-wrap justify-center gap-3">
            {primaryReports.map((report) => (
              <Button
                key={report.label}
                variant="secondary"
                size="sm"
                onClick={() => setActiveTable(report.build())}
              >
                {report.label}
              </Button>
            ))}
          </div>

          <div className="mt-3 flex flex-wrap justify-center gap-3">
            {secondaryReports.map((report) => (
              <Button
                key={report.label}
                variant="secondary"
                size="sm"
                onClick={() => setActiveTable(report.build())}
              >
                {report.label}
              </Button>
            ))}
            <Button
              variant="secondary"
              size="sm"
              onClick={() => setStyleTagOpen(true)}
            >
              Best and Worst Style by StyleTag
            </Button>
            <Button
              size="sm"
              disabled={orderedLooksBusy}
              className="bg-secondary-foreground text-secondary shadow-sm hover:bg-secondary-foreground/90"
              onClick={() => {
                if (orderedLooksBusy) return;
                setOrderedLooksBusy(true);
                toast.info('Generating Ordered Looks PDF with images…');
                exportOrderedLooksPdf(analysis.looks, {
                  title: 'Ordered Looks Report',
                  subtitle: `Market: ${marketLabel}`,
                })
                  .then((res) => {
                    if (res.exportedCount === 0) {
                      toast.info('No ordered looks found in the active market filter.');
                    } else {
                      toast.success(
                        `Downloaded PDF with ${res.exportedCount} ordered looks.`,
                      );
                    }
                  })
                  .catch((err) => {
                    console.error(err);
                    toast.error('Could not generate Ordered Looks PDF.');
                  })
                  .finally(() => {
                    setOrderedLooksBusy(false);
                  });
              }}
            >
              {orderedLooksBusy ? 'Generating PDF…' : 'Ordered Looks PDF'}
            </Button>
          </div>

          <div className="mt-10 grid gap-4 md:grid-cols-2">
            {analysis.garderobes.map((gr) => (
              <button
                key={gr.gr}
                type="button"
                onClick={() => setSelectedGarderobeGr(gr.gr)}
                className="cursor-pointer border border-border bg-card p-6 text-left transition-colors hover:border-gold"
              >
                <div className="flex items-baseline justify-between">
                  <span className="font-display text-3xl">
                    Garderobe {gr.gr}
                  </span>
                  <span className="font-display text-2xl text-gold tabular-nums">
                    {gr.completeness.toFixed(0)}%
                  </span>
                </div>
                <div className="my-3 h-px bg-gold" />
                <p className="eyebrow tabular-nums">
                  {gr.looks.length} looks · {gr.completeLooks} complete ·{' '}
                  {gr.units} pcs · {formatEuro(gr.value)}
                </p>
              </button>
            ))}
          </div>
        </div>
      ) : (
        <div className="pb-24 text-center">
          {orders.length > 0 && refRows.length === 0 ? (
            <div className="mx-auto mb-3 max-w-lg border border-amber-300 bg-amber-50/70 px-4 py-3 text-xs text-amber-900">
              Order loaded ({orders.length} rows ·{' '}
              {(
                orderStats?.fileUnits ??
                orders.reduce((sum, o) => sum + o.units, 0)
              ).toLocaleString('it-IT')}{' '}
              pcs ·{' '}
              {formatEuro(
                orderStats?.fileValue ??
                  orders.reduce((sum, o) => sum + o.value, 0),
              )}
              ). Upload the Reference Database (.csv) above to match looks and
              start analysis.
            </div>
          ) : refRows.length > 0 && orders.length === 0 ? (
            <div className="mx-auto mb-3 max-w-lg border border-border bg-card px-4 py-3 text-xs text-muted-foreground">
              Reference Database ready ({refRows.length} items). Use{' '}
              <strong className="text-foreground">Upload Production</strong> or{' '}
              <strong className="text-foreground">Upload Order xls</strong> to
              analyze buyer orders.
            </div>
          ) : (
            <p className="text-sm text-muted-foreground">
              Upload the collection reference (.csv) and a production or buyer
              order (.xls, .xlsx, .csv, or .pdf) to begin.
            </p>
          )}
          <button
            type="button"
            onClick={handleLoadSample}
            className="mt-4 cursor-pointer text-xs tracking-widest uppercase text-muted-foreground underline underline-offset-4 transition-colors hover:text-foreground"
          >
            Load sample collection
          </button>
        </div>
      )}

      <GarderobeDetailModal
        garderobe={selectedGarderobe}
        subtitle={`Market: ${marketLabel}`}
        onOpenChange={(open) => !open && setSelectedGarderobeGr(null)}
        lookPhotoOverrides={lookPhotoOverrides}
        onSetLookPhoto={(lookId, url) => {
          const next = {...lookPhotoOverrides};
          const normalized = lookId.trim().replace(/^0+/, '');
          if (url === null) {
            delete next[lookId];
            if (normalized !== lookId) delete next[normalized];
          } else {
            next[lookId] = url;
          }
          persistLookPhotos(next);
        }}
      />

      <SanityCheckModal
        report={sanityReport}
        open={sanityOpen}
        onOpenChange={setSanityOpen}
        looks={analysis.looks}
        customMappings={customMappings}
        onMapStyle={(styleKey: string, target: CustomMappingTarget | null) => {
          const next = {...customMappings};
          if (target) next[styleKey] = target;
          else delete next[styleKey];
          persistMappings(next);
        }}
        onMarkAllCommercial={() => {
          if (!sanityReport?.unmatchedItems.length) return;
          const next = {...customMappings};
          for (const item of sanityReport.unmatchedItems) {
            next[item.key] = {type: 'commercial'};
          }
          persistMappings(next);
          toast.success('All unmatched styles reconciled as Off-Look / Commercial.');
        }}
        onResetMappings={() => {
          persistMappings({});
          toast.info('Custom style mappings cleared.');
        }}
      />

      <StyleTagModal
        open={styleTagOpen}
        onOpenChange={setStyleTagOpen}
        orders={filteredOrders}
        refRows={refRows}
        subtitle={`Market: ${marketLabel}`}
      />

      <RankingTableModal
        table={activeTable}
        subtitle={`Market: ${marketLabel}`}
        onOpenChange={(open) => !open && setActiveTable(null)}
      />

      <ProductManagerModal
        open={pmOpen}
        onOpenChange={setPmOpen}
        orders={filteredOrders}
        allOrders={orders}
        orderStats={orderStats}
        refRows={refRows}
        analysis={analysis}
        marketLabel={marketLabel}
      />

      <UploadOrderXlsModal
        open={uploadOrderXlsOpen}
        onOpenChange={setUploadOrderXlsOpen}
        onImportFiles={handleOrderXlsBatchImport}
      />
    </main>
  );
}
