import ExcelJS from 'exceljs';
import Papa from 'papaparse';
import * as XLSX from 'xlsx';
import {
  cleanStr,
  extractCustomerDetailsFromRows,
  extractCustomerDetailsFromWorkbook,
  parseNumericValue,
} from './parsers';
import type {PmLang} from './pmI18n';
import type {
  AuditAnalysisResult,
  AuditAnomalyAlert,
  AuditGroupSummary,
  AuditMatrixCell,
  AuditOrderRow,
  AuditRowResult,
  AuditRowStatus,
  BenchmarkCategory,
  BenchmarkScale,
  HistoricalCurveRow,
  OrderRow,
  RefRow,
} from '../types/garderobe';

export const DEFAULT_HISTORICAL_CSV_URL =
  '/assets/aistudio/Curva_Taglie_Ottimizzata_MultiNegozio_2026-12-02__1__8a014f58.csv';
export const DEFAULT_HISTORICAL_CSV_NAME =
  'Curva_Taglie_Ottimizzata_MultiNegozio_2026-12-02 (1).csv';
export const DEFAULT_CUTOFF_LABEL = '01/12';
export const BENCHMARK_STORAGE_KEY = 'garderobe_pm_historical_curve_v1';
export const AUDIT_TOLERANCE_PP = 2.0;

const REQUIRED_BENCHMARK_HEADERS = [
  'codice_negozio',
  'categoria_merceologica',
  'scala_taglie',
  'taglia',
  'curva_attuale_pct',
  'nuova_curva_consigliata_pct',
] as const;

const SIZE_ORDER_BY_SCALE: Record<string, string[]> = {
  'Alfanumerica (XS-XL)': ['XXS', 'XS', 'S', 'M', 'L', 'XL', 'XXL'],
  'Numerica (38-50)': ['36', '38', '40', '42', '44', '46', '48', '50', '52'],
  'Calzature (35-41)': ['35', '36', '37', '38', '39', '40', '41', '42'],
  'Taglia Unica (U)': ['U'],
};

const STANDALONE_GAUSSIAN_CURVES: Record<string, Record<string, number>> = {
  'Alfanumerica (XS-XL)': {
    XS: 5,
    S: 25,
    M: 35,
    L: 25,
    XL: 10,
  },
  'Numerica (38-50)': {
    '38': 4,
    '40': 16,
    '42': 24,
    '44': 26,
    '46': 18,
    '48': 9,
    '50': 3,
  },
  'Calzature (35-41)': {
    '35': 4,
    '36': 12,
    '37': 22,
    '38': 28,
    '39': 22,
    '40': 10,
    '41': 2,
  },
  'Taglia Unica (U)': {
    U: 100,
  },
};

export function parseDecimalIt(raw: unknown): number | null {
  if (raw === null || raw === undefined) return null;
  if (typeof raw === 'number') return Number.isFinite(raw) ? raw : null;
  const trimmed = String(raw).trim();
  if (!trimmed) return null;
  const upper = trimmed.toUpperCase();
  if (upper === 'ND' || upper === 'N/D' || upper === 'NA' || upper === '-') {
    return null;
  }
  // Remove spaces and percent signs
  let s = trimmed.replace(/\s+/g, '').replace(/%/g, '');
  // Italian decimal handling: "1.234,56" -> "1234.56", "55,1" -> "55.1"
  if (s.includes(',') && s.includes('.')) {
    if (s.lastIndexOf(',') > s.lastIndexOf('.')) {
      s = s.replace(/\./g, '').replace(',', '.');
    } else {
      s = s.replace(/,/g, '');
    }
  } else if (s.includes(',')) {
    s = s.replace(',', '.');
  }
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

function normalizeHeaderKey(header: string): string {
  return header
    .replace(/^\uFEFF/, '')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
}

export function getSizeRank(scale: string, size: string): number {
  const order = SIZE_ORDER_BY_SCALE[scale] ?? [];
  const idx = order.indexOf(size.toUpperCase());
  if (idx >= 0) return idx;
  const n = Number(size);
  return Number.isFinite(n) ? 100 + n : 999;
}

export function normalizeScaleName(rawScale: string, rawSize?: string): BenchmarkScale {
  const s = rawScale.toLowerCase();
  if (s.includes('alfanumeric') || s.includes('xs-xl') || s.includes('xs')) {
    return 'Alfanumerica (XS-XL)';
  }
  if (s.includes('calzatur') || s.includes('35-41') || s.includes('shoe')) {
    return 'Calzature (35-41)';
  }
  if (s.includes('unica') || s.includes('(u)')) {
    return 'Taglia Unica (U)';
  }
  if (s.includes('numeric') || s.includes('38-50')) {
    return 'Numerica (38-50)';
  }
  if (rawSize) {
    const up = rawSize.trim().toUpperCase();
    if (['XXS', 'XS', 'S', 'M', 'L', 'XL', 'XXL'].includes(up)) {
      return 'Alfanumerica (XS-XL)';
    }
    if (up === 'U' || up === 'TU' || up === 'OS') {
      return 'Taglia Unica (U)';
    }
    const num = Number(up);
    if (Number.isFinite(num)) {
      if (num >= 35 && num <= 41 && num % 2 === 1) {
        return 'Calzature (35-41)';
      }
      return 'Numerica (38-50)';
    }
  }
  return 'Numerica (38-50)';
}

export function normalizeBenchmarkCategory(raw: string): BenchmarkCategory {
  const s = raw.toLowerCase();
  if (s.includes('calzatur') || s.includes('shoe') || s.includes('scarpe')) {
    return 'Calzature';
  }
  if (s.includes('accessor') || s.includes('taglia unica') || s.includes('bors')) {
    return 'Accessori/Taglia Unica';
  }
  if (s.includes('magli') || s.includes('knit')) {
    return 'Maglieria';
  }
  if (s.includes('capispal') || s.includes('outer') || s.includes('cappott') || s.includes('giacc')) {
    return 'Capispalla';
  }
  if (s.includes('abit') || s.includes('cerimoni') || s.includes('dress')) {
    return 'Abiti/Cerimonia';
  }
  if (s.includes('pantalon') || s.includes('gonn') || s.includes('trouser') || s.includes('skirt')) {
    return 'Pantaloni/Gonne';
  }
  return 'Maglieria';
}

function parseRawRowsToBenchmark(
  rawRecords: Array<Record<string, unknown>>,
): HistoricalCurveRow[] {
  if (rawRecords.length === 0) {
    throw new Error('Il file della curva taglie è vuoto.');
  }

  // Build normalized key lookup per first non-empty record
  const firstKeys = Object.keys(rawRecords[0] ?? {});
  const headerLookup = new Map<string, string>();
  for (const k of firstKeys) {
    headerLookup.set(normalizeHeaderKey(k), k);
  }

  const missingCols = REQUIRED_BENCHMARK_HEADERS.filter(
    (req) => !headerLookup.has(req),
  );
  if (missingCols.length > 0) {
    const isSkuSellOutCsv =
      headerLookup.has('categoria_merceologica') &&
      headerLookup.has('taglia') &&
      (headerLookup.has('pezzi_ordinati_sell_in') || headerLookup.has('sell_in_pz')) &&
      (headerLookup.has('pezzi_venduti_sell_out') || headerLookup.has('venduto_01_12_pz'));

    if (isSkuSellOutCsv) {
      const readAny = (rec: Record<string, unknown>, ...keys: string[]): unknown => {
        for (const k of keys) {
          const orig = headerLookup.get(k);
          if (orig) return rec[orig];
        }
        return undefined;
      };
      type Bucket = {
        codiceNegozio: string;
        nomePuntoVendita: string;
        categoriaMerceologica: BenchmarkCategory;
        scalaTaglie: BenchmarkScale;
        taglia: string;
        sellInPz: number;
        vendutoPz: number;
        giacenzaPz: number;
      };
      const buckets = new Map<string, Bucket>();
      const catTotals = new Map<
        string,
        {sellIn: number; sold: number; demand: number}
      >();

      for (const rec of rawRecords) {
        const taglia = cleanStr(readAny(rec, 'taglia')).toUpperCase();
        if (!taglia) continue;
        const rawCat = cleanStr(readAny(rec, 'categoria_merceologica'));
        const cat = rawCat ? normalizeBenchmarkCategory(rawCat) : 'Maglieria';
        // On apparel/footwear categories, Taglia = U represents unsized leftover stock, not a real size
        if (
          (taglia === 'U' || taglia === 'TU' || taglia === 'OS') &&
          cat !== 'Accessori/Taglia Unica'
        ) {
          continue;
        }
        const nomePv =
          cleanStr(readAny(rec, 'nome_punto_vendita', 'punto_vendita', 'negozio')) ||
          'Boutique';
        const codNeg =
          cleanStr(readAny(rec, 'codice_negozio')) ||
          nomePv.split(/[·(]/)[0].trim().slice(0, 24) ||
          'STORE';
        const rawScale = cleanStr(readAny(rec, 'scala_taglie'));
        const scala: BenchmarkScale =
          cat === 'Calzature'
            ? 'Calzature (35-41)'
            : cat === 'Accessori/Taglia Unica'
              ? 'Taglia Unica (U)'
              : normalizeScaleName(rawScale, taglia);

        const sellIn =
          parseDecimalIt(readAny(rec, 'pezzi_ordinati_sell_in', 'sell_in_pz')) ?? 0;
        const sold =
          parseDecimalIt(readAny(rec, 'pezzi_venduti_sell_out', 'venduto_01_12_pz')) ?? 0;
        const stock =
          parseDecimalIt(readAny(rec, 'giacenza_attuale_pz')) ?? Math.max(0, sellIn - sold);

        const bKey = `${codNeg}||${cat}||${scala}||${taglia}`;
        const prev = buckets.get(bKey) ?? {
          codiceNegozio: codNeg,
          nomePuntoVendita: nomePv,
          categoriaMerceologica: cat,
          scalaTaglie: scala,
          taglia,
          sellInPz: 0,
          vendutoPz: 0,
          giacenzaPz: 0,
        };
        prev.sellInPz += Math.max(0, sellIn);
        prev.vendutoPz += Math.max(0, sold);
        prev.giacenzaPz += Math.max(0, stock);
        buckets.set(bKey, prev);
      }

      for (const b of buckets.values()) {
        const gKey = `${b.codiceNegozio}||${b.categoriaMerceologica}||${b.scalaTaglie}`;
        const demand =
          b.giacenzaPz <= 0 && b.vendutoPz > 0 ? b.vendutoPz * 1.15 : b.vendutoPz;
        const cPrev = catTotals.get(gKey) ?? {sellIn: 0, sold: 0, demand: 0};
        cPrev.sellIn += b.sellInPz;
        cPrev.sold += b.vendutoPz;
        cPrev.demand += demand;
        catTotals.set(gKey, cPrev);
      }

      const outRows: HistoricalCurveRow[] = [];
      for (const b of buckets.values()) {
        const gKey = `${b.codiceNegozio}||${b.categoriaMerceologica}||${b.scalaTaglie}`;
        const tot = catTotals.get(gKey)!;
        const stPct =
          b.sellInPz > 0 ? Number(((b.vendutoPz / b.sellInPz) * 100).toFixed(1)) : null;
        const mediaCatSt =
          tot.sellIn > 0 ? Number(((tot.sold / tot.sellIn) * 100).toFixed(1)) : 0;
        const curvaAtt =
          tot.sellIn > 0 ? Number(((b.sellInPz / tot.sellIn) * 100).toFixed(1)) : 0;
        const demand =
          b.giacenzaPz <= 0 && b.vendutoPz > 0 ? b.vendutoPz * 1.15 : b.vendutoPz;
        const curvaCons =
          tot.demand > 0
            ? Number(((demand / tot.demand) * 100).toFixed(1))
            : curvaAtt;
        const delta = Number((curvaCons - curvaAtt).toFixed(1));
        const action =
          delta >= 2
            ? `Aumentare (+${delta.toFixed(1).replace('.', ',')}%)`
            : delta <= -2
              ? `Tagliare (${delta.toFixed(1).replace('.', ',')}%)`
              : 'Confermare';
        outRows.push({
          codiceNegozio: b.codiceNegozio,
          nomePuntoVendita: b.nomePuntoVendita,
          categoriaMerceologica: b.categoriaMerceologica,
          scalaTaglie: b.scalaTaglie,
          taglia: b.taglia,
          sellInPz: b.sellInPz,
          venduto0112Pz: b.vendutoPz,
          giacenzaAttualePz: b.giacenzaPz,
          sellOutPct: stPct,
          mediaCategoriaSellOutPct: mediaCatSt,
          curvaAttualePct: curvaAtt,
          nuovaCurvaConsigliataPct: curvaCons,
          deltaPct: delta,
          azioneBuyer: action,
          ordineSimulatoPz: Math.round((tot.sellIn * curvaCons) / 100),
        });
      }

      if (outRows.length === 0) {
        throw new Error('Nessuna riga valida estratta dal file Sell-Out caricato.');
      }
      return outRows;
    }

    throw new Error(
      `Schema file non valido. Colonne obbligatorie mancanti: ${missingCols.join(', ')}`,
    );
  }

  const readField = (
    rec: Record<string, unknown>,
    canonicalKey: string,
  ): unknown => {
    const orig = headerLookup.get(canonicalKey);
    return orig ? rec[orig] : undefined;
  };

  const rows: HistoricalCurveRow[] = [];
  for (const rec of rawRecords) {
    const codiceNegozio = cleanStr(readField(rec, 'codice_negozio'));
    const taglia = cleanStr(readField(rec, 'taglia')).toUpperCase();
    if (!codiceNegozio || !taglia) continue;

    const nomePuntoVendita =
      cleanStr(readField(rec, 'nome_punto_vendita')) || codiceNegozio;
    const rawCategory = cleanStr(readField(rec, 'categoria_merceologica'));
    const categoriaMerceologica = rawCategory
      ? normalizeBenchmarkCategory(rawCategory)
      : 'Maglieria';
    const scalaTaglie = normalizeScaleName(
      cleanStr(readField(rec, 'scala_taglie')),
      taglia,
    );

    const sellInPz = parseDecimalIt(readField(rec, 'sell_in_pz')) ?? 0;
    const venduto0112Pz =
      parseDecimalIt(readField(rec, 'venduto_01_12_pz')) ?? 0;
    const giacenzaAttualePz =
      parseDecimalIt(readField(rec, 'giacenza_attuale_pz')) ?? 0;
    const sellOutPct = parseDecimalIt(readField(rec, 'sell_out_pct'));
    const mediaCategoriaSellOutPct =
      parseDecimalIt(readField(rec, 'media_categoria_sell_out_pct')) ?? 0;
    const curvaAttualePct =
      parseDecimalIt(readField(rec, 'curva_attuale_pct')) ?? 0;
    const nuovaCurvaConsigliataPct =
      parseDecimalIt(readField(rec, 'nuova_curva_consigliata_pct')) ?? 0;
    const deltaPct =
      parseDecimalIt(readField(rec, 'delta_pct')) ??
      Number((nuovaCurvaConsigliataPct - curvaAttualePct).toFixed(1));
    const azioneBuyer =
      cleanStr(readField(rec, 'azione_buyer')) || 'Confermare';
    const ordineSimulatoPz =
      parseDecimalIt(readField(rec, 'ordine_simulato_pz')) ?? 0;

    rows.push({
      codiceNegozio,
      nomePuntoVendita,
      categoriaMerceologica,
      scalaTaglie,
      taglia,
      sellInPz,
      venduto0112Pz,
      giacenzaAttualePz,
      sellOutPct,
      mediaCategoriaSellOutPct,
      curvaAttualePct,
      nuovaCurvaConsigliataPct,
      deltaPct,
      azioneBuyer,
      ordineSimulatoPz,
    });
  }

  if (rows.length === 0) {
    throw new Error('Nessuna riga valida estratta dal file curva taglie.');
  }

  return rows;
}

export function parseHistoricalCurveCsvText(text: string): HistoricalCurveRow[] {
  const cleanText = text.replace(/^\uFEFF/, '');
  const firstLine = cleanText.split(/\r?\n/)[0] ?? '';
  const delimiter =
    firstLine.split(';').length >= firstLine.split(',').length ? ';' : ',';
  const parsed = Papa.parse<Record<string, unknown>>(cleanText, {
    header: true,
    delimiter,
    skipEmptyLines: true,
  });
  return parseRawRowsToBenchmark(parsed.data);
}

function readXlsxSheetToRecords(
  sheet: XLSX.WorkSheet,
  headerHints: string[],
): Array<Record<string, unknown>> {
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    defval: '',
  });
  let headerIdx = 0;
  for (let r = 0; r < Math.min(12, matrix.length); r++) {
    const rowNorms = (matrix[r] ?? []).map((cell) =>
      normalizeHeaderKey(String(cell ?? '')),
    );
    if (headerHints.some((hint) => rowNorms.includes(hint))) {
      headerIdx = r;
      break;
    }
  }
  const headers = (matrix[headerIdx] ?? []).map((cell, idx) =>
    cleanStr(cell) || `Col_${idx + 1}`,
  );
  const out: Array<Record<string, unknown>> = [];
  for (let r = headerIdx + 1; r < matrix.length; r++) {
    const arr = matrix[r] ?? [];
    if (arr.every((c) => cleanStr(c) === '')) continue;
    const obj: Record<string, unknown> = {};
    headers.forEach((h, idx) => {
      obj[h] = arr[idx] ?? '';
    });
    out.push(obj);
  }
  return out;
}

export async function parseHistoricalCurveFile(
  file: File,
): Promise<HistoricalCurveRow[]> {
  const ext = file.name.toLowerCase();
  if (ext.endsWith('.csv') || ext.endsWith('.txt')) {
    const text = await file.text();
    return parseHistoricalCurveCsvText(text);
  }
  if (ext.endsWith('.xlsx') || ext.endsWith('.xls')) {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, {type: 'array'});
    const sheetName = wb.SheetNames[0];
    const sheet = sheetName ? wb.Sheets[sheetName] : undefined;
    if (!sheetName || !sheet) {
      throw new Error('Cartella Excel priva di fogli validi.');
    }
    const records = readXlsxSheetToRecords(sheet, [
      'codice_negozio',
      'categoria_merceologica',
      'scala_taglie',
      'taglia',
    ]);
    return parseRawRowsToBenchmark(records);
  }
  throw new Error('Formato non supportato. Carica un file .csv o .xlsx.');
}

export async function parseAuditOrderFile(
  file: File,
): Promise<AuditOrderRow[]> {
  const ext = file.name.toLowerCase();
  let records: Array<Record<string, unknown>> = [];

  let fallbackCustomerName = '';

  if (ext.endsWith('.csv') || ext.endsWith('.txt')) {
    const text = (await file.text()).replace(/^\uFEFF/, '');
    const firstLine = text.split(/\r?\n/)[0] ?? '';
    const delimiter =
      firstLine.split(';').length >= firstLine.split(',').length ? ';' : ',';
    const rawGrid = Papa.parse<unknown[]>(text, {
      header: false,
      delimiter,
      skipEmptyLines: false,
    }).data;
    fallbackCustomerName = extractCustomerDetailsFromRows(
      rawGrid ?? [],
      Math.min(35, (rawGrid ?? []).length),
    ).retailer;
    const parsed = Papa.parse<Record<string, unknown>>(text, {
      header: true,
      delimiter,
      skipEmptyLines: true,
    });
    records = parsed.data;
  } else if (ext.endsWith('.xlsx') || ext.endsWith('.xls')) {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, {type: 'array'});
    fallbackCustomerName = extractCustomerDetailsFromWorkbook(wb).retailer;
    const sheetName =
      wb.SheetNames.find((s) => !/customer\s*details?/i.test(s.trim())) ??
      wb.SheetNames[0];
    const sheet = sheetName ? wb.Sheets[sheetName] : undefined;
    if (!sheetName || !sheet) {
      throw new Error('File ordine Excel senza fogli.');
    }
    if (!fallbackCustomerName) {
      const sheetGrid = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
        header: 1,
        defval: null,
      });
      fallbackCustomerName = extractCustomerDetailsFromRows(
        sheetGrid,
        Math.min(35, sheetGrid.length),
      ).retailer;
    }
    records = readXlsxSheetToRecords(sheet, [
      'categoria_merceologica',
      'categoria',
      'category',
      'taglia',
      'size',
      'quantita_ordinata_pz',
      'quantita',
      'qty',
    ]);
  } else {
    throw new Error('Formato ordine non supportato (.csv o .xlsx).');
  }

  if (records.length === 0) {
    throw new Error('Il file ordine caricato non contiene righe.');
  }

  const keys = Object.keys(records[0] ?? {});
  const byNorm = new Map<string, string>();
  for (const k of keys) byNorm.set(normalizeHeaderKey(k), k);

  const pickKey = (candidates: string[]): string | null => {
    for (const c of candidates) {
      if (byNorm.has(c)) return byNorm.get(c)!;
    }
    for (const [norm, orig] of byNorm.entries()) {
      if (candidates.some((c) => norm.includes(c))) return orig;
    }
    return null;
  };

  const storeKey = pickKey([
    'codice_negozio',
    'store_code',
    'negozio',
    'retailer',
    'punto_vendita',
    'customer_name',
    'customer_details',
    'customer',
    'client',
    'cliente',
    'ragione_sociale',
  ]);
  const storeNameKey = pickKey([
    'nome_punto_vendita',
    'store_name',
    'customer_name',
    'customer_details',
    'retailer',
    'customer',
    'cliente',
    'ragione_sociale',
  ]);
  const catKey = pickKey([
    'categoria_merceologica',
    'categoria',
    'category',
    'reparto',
    'specifica',
  ]);
  const scaleKey = pickKey(['scala_taglie', 'scala', 'scale', 'size_scale']);
  const sizeKey = pickKey(['taglia', 'size', 'tg']);
  const qtyKey = pickKey([
    'quantita_ordinata_pz',
    'quantita_ordinata',
    'quantita',
    'ordine_pz',
    'qty',
    'units',
    'pezzi',
    'sell_in_pz',
  ]);
  const valKey = pickKey([
    'valore_acquisto',
    'valore',
    'value',
    'wholesale',
    'importo',
    'budget',
  ]);

  if (!catKey || !sizeKey || !qtyKey) {
    throw new Error(
      'Colonne minime richieste nell’ordine: Categoria_Merceologica, Taglia, Quantita_Ordinata_Pz (opzionale: Codice_Negozio, Scala_Taglie, Valore_Acquisto).',
    );
  }

  const aggregated = new Map<string, AuditOrderRow>();
  for (const rec of records) {
    const rawQty = parseDecimalIt(rec[qtyKey]);
    if (rawQty === null || rawQty <= 0) continue;

    const defaultCustomer = fallbackCustomerName || 'CONSOLIDATO';
    const codiceNegozio = storeKey
      ? cleanStr(rec[storeKey]) || defaultCustomer
      : defaultCustomer;
    const nomePuntoVendita = storeNameKey
      ? cleanStr(rec[storeNameKey]) || codiceNegozio
      : codiceNegozio;
    const categoriaMerceologica = normalizeBenchmarkCategory(
      cleanStr(rec[catKey]),
    );
    const taglia = cleanStr(rec[sizeKey]).toUpperCase();
    if (!taglia) continue;

    const scalaTaglie = scaleKey
      ? normalizeScaleName(cleanStr(rec[scaleKey]), taglia)
      : normalizeScaleName('', taglia);

    const valore = valKey ? parseNumericValue(rec[valKey]) : 0;

    const mapKey = `${codiceNegozio}||${categoriaMerceologica}||${scalaTaglie}||${taglia}`;
    const existing = aggregated.get(mapKey);
    if (existing) {
      existing.quantitaOrdinataPz += rawQty;
      existing.valoreAcquisto = (existing.valoreAcquisto ?? 0) + valore;
    } else {
      aggregated.set(mapKey, {
        codiceNegozio,
        nomePuntoVendita,
        categoriaMerceologica,
        scalaTaglie,
        taglia,
        quantitaOrdinataPz: rawQty,
        valoreAcquisto: valore,
      });
    }
  }

  const result = Array.from(aggregated.values());
  if (result.length === 0) {
    throw new Error('Nessuna riga con quantità > 0 trovata nel file ordine.');
  }
  return result;
}

function inferCollectionCategory(
  order: OrderRow,
  ref: RefRow | undefined,
): BenchmarkCategory {
  const txt =
    `${ref?.specifica ?? ''} ${order.category} ${order.subcategory} ${order.styleName}`.toLowerCase();

  if (
    /scarp|shoe|stival|boot|sandal|mocass|sneaker|pump|decollet|calzatur/.test(
      txt,
    )
  ) {
    return 'Calzature';
  }
  if (
    ref?.isAccessory ||
    /accessor|bors|bag|cintur|belt|gioiell|jewel|bijou|collan|orecchin|braccial|sciarp|stol|foulard|cappell|guant|portafogl|occhial|spilla/.test(
      txt,
    )
  ) {
    return 'Accessori/Taglia Unica';
  }
  if (/magli|knit|cardigan|pull|polo|dolcevita|cashmere|twin|gilet/.test(txt)) {
    return 'Maglieria';
  }
  if (
    /cappott|coat|piumin|parka|trench|giubb|soprabit|mantell|pellicc|outer|giacc|jacket|blazer|spolverin/.test(
      txt,
    )
  ) {
    return 'Capispalla';
  }
  if (/abit|dress|cerimoni|tuta|jumpsuit|tubin/.test(txt)) {
    return 'Abiti/Cerimonia';
  }
  if (/pantalon|trouser|jeans|denim|gonn|skirt|culotte|legging/.test(txt)) {
    return 'Pantaloni/Gonne';
  }
  return 'Maglieria';
}

function mapRawOrderSizeToBenchmark(
  rawSize: string,
  category: BenchmarkCategory,
): {scalaTaglie: BenchmarkScale; taglia: string} {
  const s = rawSize.trim().toUpperCase().replace(/^TG\.?\s*/i, '');
  if (['XXS', 'XS', 'S', 'M', 'L', 'XL', 'XXL'].includes(s)) {
    return {
      scalaTaglie: 'Alfanumerica (XS-XL)',
      taglia: s === 'XXS' ? 'XS' : s === 'XXL' ? 'XL' : s,
    };
  }
  if (['U', 'TU', 'OS', 'ONE SIZE', 'TAGLIA UNICA', 'UNICA'].includes(s)) {
    return {scalaTaglie: 'Taglia Unica (U)', taglia: 'U'};
  }
  const numMatch = s.match(/\d{2}/);
  if (numMatch) {
    const n = Number(numMatch[0]);
    if (category === 'Calzature' && n >= 35 && n <= 42) {
      return {scalaTaglie: 'Calzature (35-41)', taglia: String(n)};
    }
    if (n >= 36 && n <= 52) {
      const clamped = n < 38 ? 38 : n > 50 ? 50 : n;
      return {scalaTaglie: 'Numerica (38-50)', taglia: String(clamped)};
    }
  }
  if (category === 'Accessori/Taglia Unica') {
    return {scalaTaglie: 'Taglia Unica (U)', taglia: 'U'};
  }
  return {scalaTaglie: 'Numerica (38-50)', taglia: '44'};
}

export function resolveBenchmarkStoreCode(
  retailerOrCode: string,
  benchmarkRows: HistoricalCurveRow[],
): string | null {
  if (!retailerOrCode || benchmarkRows.length === 0) return null;
  const trimmed = retailerOrCode.trim();
  const low = trimmed.toLowerCase();

  // Direct Codice_Negozio match
  const exactCode = benchmarkRows.find(
    (b) => b.codiceNegozio.toLowerCase() === low,
  );
  if (exactCode) return exactCode.codiceNegozio;

  // Direct Nome_Punto_Vendita match
  const exactName = benchmarkRows.find(
    (b) => b.nomePuntoVendita.toLowerCase() === low,
  );
  if (exactName) return exactName.codiceNegozio;

  // Smart keyword matching for the 7 Luisa Spagnoli Russian stores
  if (low.includes('gum') || low.includes('гум') || low.includes('ms-gm')) {
    return 'Ms-Gm-Ls';
  }
  if (
    low.includes('mega') ||
    low.includes('мега') ||
    low.includes('теплый') ||
    low.includes('teply') ||
    low.includes('ms-me')
  ) {
    return 'Ms-Me-Ls';
  }
  if (
    low.includes('metropolis') ||
    low.includes('метрополис') ||
    low.includes('ms-mt')
  ) {
    return 'Ms-Mt-Ls';
  }
  if (low.includes('vesna') || low.includes('весна') || low.includes('ms-vs')) {
    return 'Ms-Vs-Ls';
  }
  if (
    low.includes('aviapark') ||
    low.includes('авиапарк') ||
    low.includes('ms-av')
  ) {
    return 'Ms-Av-Ls';
  }
  if (
    low.includes('internet') ||
    low.includes('интернет') ||
    low.includes('online') ||
    low.includes('e-com') ||
    low.includes('ms-ib')
  ) {
    return 'Ms-Ib-Be';
  }
  if (
    low.includes('crocus') ||
    low.includes('крокус') ||
    low === 'transfer'
  ) {
    return 'TRANSFER';
  }

  return null;
}

export function buildAuditOrdersFromCollection(
  orders: OrderRow[],
  refRows: RefRow[],
  benchmarkRows: HistoricalCurveRow[],
): AuditOrderRow[] {
  const refByKey = new Map<string, RefRow>();
  for (const r of refRows) {
    if (!refByKey.has(r.key)) refByKey.set(r.key, r);
  }

  const agg = new Map<string, AuditOrderRow>();
  const addEntry = (
    codiceNegozio: string,
    nomePuntoVendita: string,
    categoriaMerceologica: BenchmarkCategory,
    scalaTaglie: BenchmarkScale,
    taglia: string,
    units: number,
    value: number,
  ) => {
    if (units <= 0) return;
    const k = `${codiceNegozio}||${categoriaMerceologica}||${scalaTaglie}||${taglia}`;
    const prev = agg.get(k);
    if (prev) {
      prev.quantitaOrdinataPz += units;
      prev.valoreAcquisto = (prev.valoreAcquisto ?? 0) + value;
    } else {
      agg.set(k, {
        codiceNegozio,
        nomePuntoVendita,
        categoriaMerceologica,
        scalaTaglie,
        taglia,
        quantitaOrdinataPz: units,
        valoreAcquisto: value,
      });
    }
  };

  for (const ord of orders) {
    if (ord.units <= 0) continue;
    const ref = refByKey.get(ord.key);
    const category = inferCollectionCategory(ord, ref);

    const matchedStoreCode = resolveBenchmarkStoreCode(
      ord.retailer,
      benchmarkRows,
    );
    const codiceNegozio =
      matchedStoreCode || cleanStr(ord.retailer) || 'CONSOLIDATO';
    const matchedStoreName = matchedStoreCode
      ? (benchmarkRows.find((b) => b.codiceNegozio === matchedStoreCode)
          ?.nomePuntoVendita ?? ord.retailer)
      : cleanStr(ord.retailer) || 'Ordine Consolidato FW27';

    const sizeEntries = ord.sizeUnits
      ? Object.entries(ord.sizeUnits).filter(([, q]) => q > 0)
      : [];

    if (sizeEntries.length > 0) {
      const sumExplicit = sizeEntries.reduce((s, [, q]) => s + q, 0);
      for (const [rawSize, qty] of sizeEntries) {
        const mapped = mapRawOrderSizeToBenchmark(rawSize, category);
        const shareValue =
          sumExplicit > 0 ? (ord.value * qty) / sumExplicit : 0;
        addEntry(
          codiceNegozio,
          matchedStoreName,
          category,
          mapped.scalaTaglie,
          mapped.taglia,
          qty,
          shareValue,
        );
      }
    } else if (category === 'Accessori/Taglia Unica') {
      addEntry(
        codiceNegozio,
        matchedStoreName,
        category,
        'Taglia Unica (U)',
        'U',
        ord.units,
        ord.value,
      );
    } else {
      // Proportional fallback across standard Numerica 38-50 with exact unit conservation
      const weights = STANDALONE_GAUSSIAN_CURVES['Numerica (38-50)'];
      const entries = Object.entries(weights);
      const rounded = entries.map(([sz, w]) => ({
        sz,
        w,
        pcs: Math.round(((ord.units * w) / 100) * 10) / 10,
      }));
      const roundedSum = rounded.reduce((s, r) => s + r.pcs, 0);
      const diff = Number((ord.units - roundedSum).toFixed(1));
      if (diff !== 0) {
        const peak = rounded.find((r) => r.sz === '44') ?? rounded[0];
        if (peak) {
          peak.pcs = Math.max(0, Number((peak.pcs + diff).toFixed(1)));
        }
      }
      for (const item of rounded) {
        const val = (ord.value * item.w) / 100;
        addEntry(
          codiceNegozio,
          matchedStoreName,
          category,
          'Numerica (38-50)',
          item.sz,
          item.pcs,
          val,
        );
      }
    }
  }

  return Array.from(agg.values());
}

/**
 * Builds consolidated multi-store weighted benchmark curves per (Categoria, Scala, Taglia)
 * excluding TRANSFER rows so unmapped retailers can still be audited cleanly against historical performance.
 */
function buildConsolidatedBenchmarkLookup(
  benchmarkRows: HistoricalCurveRow[],
): Map<string, HistoricalCurveRow> {
  const buckets = new Map<
    string,
    {
      categoria: string;
      scala: string;
      taglia: string;
      sellIn: number;
      venduto: number;
      giacenza: number;
      mediaWeighted: number;
      weightSum: number;
      curvaWeighted: number;
      consigliataWeighted: number;
      count: number;
    }
  >();

  for (const row of benchmarkRows) {
    if (row.codiceNegozio.toUpperCase() === 'TRANSFER') continue;
    const key = `${row.categoriaMerceologica}||${row.scalaTaglie}||${row.taglia}`;
    const w = Math.max(1, row.sellInPz);
    const prev = buckets.get(key);
    if (prev) {
      prev.sellIn += row.sellInPz;
      prev.venduto += row.venduto0112Pz;
      prev.giacenza += row.giacenzaAttualePz;
      prev.mediaWeighted += row.mediaCategoriaSellOutPct * w;
      prev.curvaWeighted += row.curvaAttualePct * w;
      prev.consigliataWeighted += row.nuovaCurvaConsigliataPct * w;
      prev.weightSum += w;
      prev.count += 1;
    } else {
      buckets.set(key, {
        categoria: row.categoriaMerceologica,
        scala: row.scalaTaglie,
        taglia: row.taglia,
        sellIn: row.sellInPz,
        venduto: row.venduto0112Pz,
        giacenza: row.giacenzaAttualePz,
        mediaWeighted: row.mediaCategoriaSellOutPct * w,
        weightSum: w,
        curvaWeighted: row.curvaAttualePct * w,
        consigliataWeighted: row.nuovaCurvaConsigliataPct * w,
        count: 1,
      });
    }
  }

  // Re-normalize curves per (Categoria, Scala) so Consigliata% and Attuale% sum to 100
  const groupTotals = new Map<string, {att: number; cons: number}>();
  const intermediate = new Map<string, HistoricalCurveRow>();

  for (const [key, b] of buckets.entries()) {
    const sellOutPct =
      b.sellIn > 0
        ? Number(((b.venduto / b.sellIn) * 100).toFixed(1))
        : null;
    const media = b.weightSum > 0 ? b.mediaWeighted / b.weightSum : 0;
    const curva = b.weightSum > 0 ? b.curvaWeighted / b.weightSum : 0;
    const cons = b.weightSum > 0 ? b.consigliataWeighted / b.weightSum : 0;
    const delta = Number((cons - curva).toFixed(1));
    const gKey = `${b.categoria}||${b.scala}`;
    const gt = groupTotals.get(gKey) ?? {att: 0, cons: 0};
    gt.att += curva;
    gt.cons += cons;
    groupTotals.set(gKey, gt);

    let azione = 'Confermare';
    if (delta >= 4 && (sellOutPct ?? 0) >= media) {
      azione = `Aumentare (+${delta.toFixed(1)}%)`;
    } else if (delta <= -3 || ((sellOutPct ?? 100) < media - 8 && b.sellIn > 3)) {
      azione = `Tagliare (${delta.toFixed(1)}%)`;
    }

    intermediate.set(key, {
      codiceNegozio: 'CONSOLIDATO',
      nomePuntoVendita: 'Media Rete MultiNegozio',
      categoriaMerceologica: b.categoria,
      scalaTaglie: b.scala,
      taglia: b.taglia,
      sellInPz: b.sellIn,
      venduto0112Pz: b.venduto,
      giacenzaAttualePz: b.giacenza,
      sellOutPct,
      mediaCategoriaSellOutPct: Number(media.toFixed(1)),
      curvaAttualePct: curva,
      nuovaCurvaConsigliataPct: cons,
      deltaPct: delta,
      azioneBuyer: azione,
      ordineSimulatoPz: 0,
    });
  }

  for (const [key, row] of intermediate.entries()) {
    const gt = groupTotals.get(
      `${row.categoriaMerceologica}||${row.scalaTaglie}`,
    );
    if (gt && gt.att > 0 && gt.cons > 0) {
      row.curvaAttualePct = Number(((row.curvaAttualePct / gt.att) * 100).toFixed(1));
      row.nuovaCurvaConsigliataPct = Number(
        ((row.nuovaCurvaConsigliataPct / gt.cons) * 100).toFixed(1),
      );
      row.deltaPct = Number(
        (row.nuovaCurvaConsigliataPct - row.curvaAttualePct).toFixed(1),
      );
    }
    intermediate.set(key, row);
  }

  return intermediate;
}

export function runOrderAudit(
  orderRows: AuditOrderRow[],
  benchmarkRows: HistoricalCurveRow[],
  options?: {
    fallbackStoreCode?: string; // '__AUTO__' | '__CONSOLIDATED__' | specific Codice_Negozio
    lang?: PmLang;
  },
): AuditAnalysisResult {
  const isStandalone = benchmarkRows.length === 0;
  const fallbackMode = options?.fallbackStoreCode ?? '__AUTO__';
  const lang: PmLang = options?.lang ?? 'it';

  const consolidatedLookup = isStandalone
    ? new Map<string, HistoricalCurveRow>()
    : buildConsolidatedBenchmarkLookup(benchmarkRows);

  // Build exact benchmark lookup by store + category + scale + size
  const benchmarkByExactKey = new Map<string, HistoricalCurveRow>();
  const benchmarkSizesByGroup = new Map<string, HistoricalCurveRow[]>();
  const storeNameMap = new Map<string, string>();

  for (const b of benchmarkRows) {
    storeNameMap.set(b.codiceNegozio, b.nomePuntoVendita);
    const exactKey = `${b.codiceNegozio}||${b.categoriaMerceologica}||${b.scalaTaglie}||${b.taglia}`;
    benchmarkByExactKey.set(exactKey, b);
    const grpKey = `${b.codiceNegozio}||${b.categoriaMerceologica}||${b.scalaTaglie}`;
    const arr = benchmarkSizesByGroup.get(grpKey) ?? [];
    arr.push(b);
    benchmarkSizesByGroup.set(grpKey, arr);
  }

  // Group order rows strictly by Codice_Negozio + Categoria_Merceologica + Scala_Taglie
  const orderGroups = new Map<
    string,
    {
      codiceNegozio: string;
      nomePuntoVendita: string;
      categoria: string;
      scala: string;
      totalUnits: number;
      totalValue: number;
      bySize: Map<string, {units: number; value: number}>;
    }
  >();

  for (const row of orderRows) {
    const grpKey = `${row.codiceNegozio}||${row.categoriaMerceologica}||${row.scalaTaglie}`;
    let grp = orderGroups.get(grpKey);
    if (!grp) {
      grp = {
        codiceNegozio: row.codiceNegozio,
        nomePuntoVendita: row.nomePuntoVendita,
        categoria: row.categoriaMerceologica,
        scala: row.scalaTaglie,
        totalUnits: 0,
        totalValue: 0,
        bySize: new Map(),
      };
      orderGroups.set(grpKey, grp);
    }
    grp.totalUnits += row.quantitaOrdinataPz;
    grp.totalValue += row.valoreAcquisto ?? 0;
    const prevSz = grp.bySize.get(row.taglia) ?? {units: 0, value: 0};
    prevSz.units += row.quantitaOrdinataPz;
    prevSz.value += row.valoreAcquisto ?? 0;
    grp.bySize.set(row.taglia, prevSz);
  }

  const allAuditRows: AuditRowResult[] = [];
  const allGroups: AuditGroupSummary[] = [];

  for (const [groupKey, grp] of orderGroups.entries()) {
    // Resolve which historical store benchmark applies to this order group
    let resolvedBenchmarkStore = 'CONSOLIDATO';
    if (!isStandalone) {
      if (fallbackMode !== '__AUTO__' && fallbackMode !== '__CONSOLIDATED__') {
        resolvedBenchmarkStore = fallbackMode;
      } else if (fallbackMode === '__AUTO__') {
        const directCode = resolveBenchmarkStoreCode(
          grp.codiceNegozio,
          benchmarkRows,
        );
        resolvedBenchmarkStore = directCode ?? 'CONSOLIDATO';
      } else {
        resolvedBenchmarkStore = 'CONSOLIDATO';
      }
    }

    // Collect union of sizes from order AND benchmark for this group
    const sizeSet = new Set<string>(grp.bySize.keys());
    if (isStandalone) {
      const gauss = STANDALONE_GAUSSIAN_CURVES[grp.scala];
      if (gauss) {
        for (const sz of Object.keys(gauss)) sizeSet.add(sz);
      }
    } else if (resolvedBenchmarkStore !== 'CONSOLIDATO') {
      const bRows =
        benchmarkSizesByGroup.get(
          `${resolvedBenchmarkStore}||${grp.categoria}||${grp.scala}`,
        ) ?? [];
      if (bRows.length > 0) {
        for (const b of bRows) sizeSet.add(b.taglia);
      } else {
        for (const b of consolidatedLookup.values()) {
          if (
            b.categoriaMerceologica === grp.categoria &&
            b.scalaTaglie === grp.scala
          ) {
            sizeSet.add(b.taglia);
          }
        }
      }
    } else {
      for (const b of consolidatedLookup.values()) {
        if (
          b.categoriaMerceologica === grp.categoria &&
          b.scalaTaglie === grp.scala
        ) {
          sizeSet.add(b.taglia);
        }
      }
    }

    const sortedSizes = Array.from(sizeSet).sort(
      (a, b) => getSizeRank(grp.scala, a) - getSizeRank(grp.scala, b),
    );

    const avgUnitPrice =
      grp.totalUnits > 0 && grp.totalValue > 0
        ? grp.totalValue / grp.totalUnits
        : 0;

    const groupRows: AuditRowResult[] = [];
    let absDeviationSum = 0;
    let groupHistSellIn = 0;
    let groupOverBuy = 0;
    let groupUnderBuy = 0;
    let groupConflicts = 0;
    let groupAnomalies = 0;

    for (const taglia of sortedSizes) {
      const ordSz = grp.bySize.get(taglia) ?? {units: 0, value: 0};
      const qty = Math.round(ordSz.units * 10) / 10;
      const quotaOrdinePct =
        grp.totalUnits > 0
          ? Number(((qty / grp.totalUnits) * 100).toFixed(1))
          : 0;

      let histRow: HistoricalCurveRow | undefined;
      if (!isStandalone) {
        if (resolvedBenchmarkStore !== 'CONSOLIDATO') {
          histRow = benchmarkByExactKey.get(
            `${resolvedBenchmarkStore}||${grp.categoria}||${grp.scala}||${taglia}`,
          );
        }
        if (!histRow) {
          histRow = consolidatedLookup.get(
            `${grp.categoria}||${grp.scala}||${taglia}`,
          );
        }
      }

      const gaussTarget =
        STANDALONE_GAUSSIAN_CURVES[grp.scala]?.[taglia] ?? 0;

      const curvaStoricaPct = histRow ? histRow.curvaAttualePct : gaussTarget;
      const curvaConsigliataPct = histRow
        ? histRow.nuovaCurvaConsigliataPct
        : gaussTarget;

      const pezziIdeali = Math.round((grp.totalUnits * curvaConsigliataPct) / 100);
      const deltaPezzi = Math.round(qty - pezziIdeali);
      const scostamentoConsigliataPp = Number(
        (quotaOrdinePct - curvaConsigliataPct).toFixed(1),
      );
      const scostamentoStoricaPp = Number(
        (quotaOrdinePct - curvaStoricaPct).toFixed(1),
      );

      absDeviationSum += Math.abs(scostamentoConsigliataPp);

      const sellInStorico = histRow ? histRow.sellInPz : 0;
      const vendutoStorico = histRow ? histRow.venduto0112Pz : 0;
      const giacenzaStorica = histRow ? histRow.giacenzaAttualePz : 0;
      const sellOutPct = histRow ? histRow.sellOutPct : null;
      const mediaCategoriaSellOutPct = histRow
        ? histRow.mediaCategoriaSellOutPct
        : null;
      const rawAzioneBuyer = histRow ? histRow.azioneBuyer : '';
      const azioneLow = rawAzioneBuyer.toLowerCase();
      const azioneBuyer = histRow
        ? rawAzioneBuyer
        : isStandalone
          ? lang === 'en'
            ? 'Standard Gaussian Curve'
            : lang === 'ru'
              ? 'Стандартная кривая Гаусса'
              : 'Curva Standard Gaussiana'
          : lang === 'en'
            ? 'Not in historical DB'
            : lang === 'ru'
              ? 'Нет в базе истории'
              : 'Non presente in storico';

      groupHistSellIn += sellInStorico;

      // Classify Audit Status (±2.0 pp threshold)
      let status: AuditRowStatus = 'allineato';
      let suggestedAction =
        lang === 'en'
          ? 'Aligned · Confirm'
          : lang === 'ru'
            ? 'В норме · Подтвердить'
            : 'Allineato · Confermare';

      if (scostamentoConsigliataPp > AUDIT_TOLERANCE_PP) {
        status = 'sovra_ordinato';
        const trimPcs = Math.max(1, Math.abs(deltaPezzi));
        const ppStr = scostamentoConsigliataPp.toFixed(1);
        suggestedAction =
          lang === 'en'
            ? `Trim -${trimPcs} pcs (+${ppStr} pp)`
            : lang === 'ru'
              ? `Сократить -${trimPcs} шт (+${ppStr} п.п.)`
              : `Tagliare -${trimPcs} pz (+${ppStr} pp)`;
      } else if (scostamentoConsigliataPp < -AUDIT_TOLERANCE_PP) {
        status = 'sotto_ordinato';
        const addPcs = Math.max(1, Math.abs(deltaPezzi));
        const ppStr = scostamentoConsigliataPp.toFixed(1);
        suggestedAction =
          lang === 'en'
            ? `Add +${addPcs} pcs (${ppStr} pp)`
            : lang === 'ru'
              ? `Добавить +${addPcs} шт (${ppStr} п.п.)`
              : `Integrare +${addPcs} pz (${ppStr} pp)`;
      }

      // Conflict detection vs Azione_Buyer
      let conflictType: AuditRowResult['conflictType'] = 'none';
      let conflictReason: string | null = null;

      if (
        !isStandalone &&
        azioneLow.startsWith('tagliare') &&
        (scostamentoConsigliataPp > AUDIT_TOLERANCE_PP ||
          (deltaPezzi > 0 && scostamentoStoricaPp > 1))
      ) {
        conflictType = 'expand_on_cut';
        const addDelta = Math.max(1, deltaPezzi);
        conflictReason =
          lang === 'en'
            ? `Conflict: 1/12 history indicates "${rawAzioneBuyer}", but the new order expands this size (+${addDelta} pcs above recommended).`
            : lang === 'ru'
              ? `Конфликт: история 1/12 требует «${rawAzioneBuyer}», но новый заказ расширяет этот размер (+${addDelta} шт к рекомендации).`
              : `Conflitto: storico 1/12 indica "${rawAzioneBuyer}", ma il nuovo ordine espande la taglia (+${addDelta} pz rispetto alla consigliata).`;
        groupConflicts++;
      } else if (
        !isStandalone &&
        azioneLow.startsWith('aumentare') &&
        (scostamentoConsigliataPp < -AUDIT_TOLERANCE_PP || deltaPezzi < 0)
      ) {
        conflictType = 'short_on_boost';
        conflictReason =
          lang === 'en'
            ? `Conflict: 1/12 history indicates "${rawAzioneBuyer}", yet this size is under-allocated in the order (${deltaPezzi} pcs).`
            : lang === 'ru'
              ? `Конфликт: история 1/12 требует «${rawAzioneBuyer}», но в заказе этот размер недозаказан (${deltaPezzi} шт).`
              : `Conflitto: storico 1/12 indica "${rawAzioneBuyer}", ma la taglia è sotto-allocata nell'ordine (${deltaPezzi} pz).`;
        groupConflicts++;
      }

      // Over-buying / Under-buying risk classification
      const isLowSellOut =
        sellOutPct !== null
          ? sellOutPct < 45 ||
            (mediaCategoriaSellOutPct !== null &&
              sellOutPct < mediaCategoriaSellOutPct - 5)
          : false;
      const isHighSellOut =
        sellOutPct !== null &&
        mediaCategoriaSellOutPct !== null &&
        sellOutPct >= mediaCategoriaSellOutPct;

      if (
        deltaPezzi > 0 &&
        (status === 'sovra_ordinato' ||
          azioneLow.startsWith('tagliare') ||
          isLowSellOut)
      ) {
        groupOverBuy += deltaPezzi;
      }
      if (
        deltaPezzi < 0 &&
        (status === 'sotto_ordinato' ||
          azioneLow.startsWith('aumentare') ||
          isHighSellOut)
      ) {
        groupUnderBuy += Math.abs(deltaPezzi);
      }

      // Anomaly detection (TRANSFER / Verifica Stock / Low Sample <= 3 pz)
      let isAnomaly = false;
      let anomalyReason: string | null = null;
      if (histRow) {
        if (histRow.codiceNegozio.toUpperCase() === 'TRANSFER') {
          isAnomaly = true;
          anomalyReason =
            lang === 'en'
              ? 'TRANSFER / Crocus origin (0 Sell-In, transfers only). Exclude from automatic scaling.'
              : lang === 'ru'
                ? 'Источник TRANSFER / Крокус (Sell-In 0, только перемещения). Исключить из авторасчёта.'
                : 'Origine TRANSFER / Crocus (Sell-In 0, soli trasferimenti). Escludere da scalatura automatica.';
        } else if (azioneLow.includes('verifica stock')) {
          isAnomaly = true;
          anomalyReason =
            lang === 'en'
              ? `${rawAzioneBuyer}: units sold exceed initial load (${histRow.venduto0112Pz} sold vs ${histRow.sellInPz} loaded).`
              : lang === 'ru'
                ? `${rawAzioneBuyer}: продано больше начальной поставки (${histRow.venduto0112Pz} шт продано при ${histRow.sellInPz} в Sell-In).`
                : `${rawAzioneBuyer}: venduto superiore al carico iniziale (${histRow.venduto0112Pz} venduti su ${histRow.sellInPz} caricati).`;
        } else if (histRow.sellInPz > 0 && histRow.sellInPz <= 3) {
          isAnomaly = true;
          anomalyReason =
            lang === 'en'
              ? `Low sample (${histRow.sellInPz} pcs loaded): avoid auto-scaling on recommended curve (${histRow.nuovaCurvaConsigliataPct}%).`
              : lang === 'ru'
                ? `Малая выборка (${histRow.sellInPz} шт): не масштабировать автоматически по кривой (${histRow.nuovaCurvaConsigliataPct}%).`
                : `Campione ridotto (${histRow.sellInPz} pz caricati): evitare scalatura automatica sulla curva consigliata (${histRow.nuovaCurvaConsigliataPct}%).`;
        }
      }
      if (isAnomaly) groupAnomalies++;

      const rowResult: AuditRowResult = {
        id: `${groupKey}||${taglia}`,
        codiceNegozio: grp.codiceNegozio,
        nomePuntoVendita: grp.nomePuntoVendita,
        benchmarkStoreCode: resolvedBenchmarkStore,
        categoriaMerceologica: grp.categoria,
        scalaTaglie: grp.scala,
        taglia,
        sellInStorico,
        vendutoStorico,
        giacenzaStorica,
        sellOutPct,
        mediaCategoriaSellOutPct,
        curvaStoricaPct,
        curvaConsigliataPct,
        azioneBuyer,
        quantitaOrdineCaricato: qty,
        valoreStimatoOrdine:
          ordSz.value > 0 ? ordSz.value : qty * avgUnitPrice,
        quotaOrdinePct,
        pezziIdeali,
        deltaPezzi,
        scostamentoConsigliataPp,
        scostamentoStoricaPp,
        status,
        suggestedAction,
        conflictType,
        conflictReason,
        isAnomaly,
        anomalyReason,
        hasHistoricalRow: Boolean(histRow),
      };

      groupRows.push(rowResult);
      allAuditRows.push(rowResult);
    }

    const alignmentScore = Number(
      Math.max(0, Math.min(100, 100 - absDeviationSum / 2)).toFixed(1),
    );
    const groupStatus: AuditRowStatus =
      alignmentScore >= 85
        ? 'allineato'
        : groupOverBuy >= groupUnderBuy
          ? 'sovra_ordinato'
          : 'sotto_ordinato';

    allGroups.push({
      groupKey,
      codiceNegozio: grp.codiceNegozio,
      nomePuntoVendita: grp.nomePuntoVendita,
      categoriaMerceologica: grp.categoria,
      scalaTaglie: grp.scala,
      orderUnits: grp.totalUnits,
      orderValue: grp.totalValue,
      historicalSellInUnits: groupHistSellIn,
      alignmentScore,
      overBuyUnits: groupOverBuy,
      underBuyUnits: groupUnderBuy,
      conflictCount: groupConflicts,
      anomalyCount: groupAnomalies,
      status: groupStatus,
      rows: groupRows,
    });
  }

  // Build Store x Category Matrix
  const matrixMap = new Map<
    string,
    {
      codiceNegozio: string;
      nomePuntoVendita: string;
      categoria: string;
      units: number;
      histSellIn: number;
      weightedScore: number;
      overBuy: number;
      underBuy: number;
      conflicts: number;
    }
  >();

  for (const g of allGroups) {
    const k = `${g.codiceNegozio}||${g.categoriaMerceologica}`;
    const prev = matrixMap.get(k);
    if (prev) {
      prev.units += g.orderUnits;
      prev.histSellIn += g.historicalSellInUnits;
      prev.weightedScore += g.alignmentScore * Math.max(1, g.orderUnits);
      prev.overBuy += g.overBuyUnits;
      prev.underBuy += g.underBuyUnits;
      prev.conflicts += g.conflictCount;
    } else {
      matrixMap.set(k, {
        codiceNegozio: g.codiceNegozio,
        nomePuntoVendita: g.nomePuntoVendita,
        categoria: g.categoriaMerceologica,
        units: g.orderUnits,
        histSellIn: g.historicalSellInUnits,
        weightedScore: g.alignmentScore * Math.max(1, g.orderUnits),
        overBuy: g.overBuyUnits,
        underBuy: g.underBuyUnits,
        conflicts: g.conflictCount,
      });
    }
  }

  const matrixCells: AuditMatrixCell[] = Array.from(matrixMap.values()).map(
    (m) => {
      const score = Number(
        (m.weightedScore / Math.max(1, m.units)).toFixed(1),
      );
      const status: AuditMatrixCell['status'] =
        score >= 85 && m.conflicts === 0
          ? 'green'
          : score >= 70
            ? 'amber'
            : 'red';
      return {
        codiceNegozio: m.codiceNegozio,
        nomePuntoVendita: m.nomePuntoVendita,
        categoriaMerceologica: m.categoria,
        orderUnits: m.units,
        historicalSellInUnits: m.histSellIn,
        alignmentScore: score,
        deltaUnitsNet: m.overBuy - m.underBuy,
        overBuyUnits: m.overBuy,
        underBuyUnits: m.underBuy,
        conflictCount: m.conflicts,
        status,
      };
    },
  );

  // Extract Anomalies directly from the active benchmark DB + matched order anomalies
  const anomalies: AuditAnomalyAlert[] = [];
  if (!isStandalone) {
    for (let bIdx = 0; bIdx < benchmarkRows.length; bIdx++) {
      const b = benchmarkRows[bIdx];
      const azLow = b.azioneBuyer.toLowerCase();
      if (b.codiceNegozio.toUpperCase() === 'TRANSFER') {
        if (anomalies.filter((a) => a.kind === 'transfer').length < 6) {
          anomalies.push({
            id: `b-${bIdx}-${b.codiceNegozio}-${b.categoriaMerceologica}-${b.scalaTaglie}-${b.taglia}`,
            codiceNegozio: b.codiceNegozio,
            nomePuntoVendita: b.nomePuntoVendita,
            categoriaMerceologica: b.categoriaMerceologica,
            scalaTaglie: b.scalaTaglie,
            taglia: b.taglia,
            sellInPz: b.sellInPz,
            vendutoPz: b.venduto0112Pz,
            azioneBuyer: b.azioneBuyer,
            severity: 'warning',
            kind: 'transfer',
            message:
              lang === 'en'
                ? `${b.nomePuntoVendita}: TRANSFER row (${b.venduto0112Pz} sold on 0 Sell-In, Sell-Out N/A). Exclude from direct replenishment.`
                : lang === 'ru'
                  ? `${b.nomePuntoVendita}: строка TRANSFER (${b.venduto0112Pz} продано при Sell-In 0, Sell-Out Н/Д). Исключить из прямого заказа.`
                  : `${b.nomePuntoVendita}: riga TRANSFER (${b.venduto0112Pz} venduti su Sell-In 0, Sell-Out ND). Escludere da ordinativo diretto.`,
          });
        }
      } else if (azLow.includes('verifica stock')) {
        anomalies.push({
          id: `b-${bIdx}-${b.codiceNegozio}-${b.categoriaMerceologica}-${b.scalaTaglie}-${b.taglia}`,
          codiceNegozio: b.codiceNegozio,
          nomePuntoVendita: b.nomePuntoVendita,
          categoriaMerceologica: b.categoriaMerceologica,
          scalaTaglie: b.scalaTaglie,
          taglia: b.taglia,
          sellInPz: b.sellInPz,
          vendutoPz: b.venduto0112Pz,
          azioneBuyer: b.azioneBuyer,
          severity: 'critical',
          kind: 'verifica_stock',
          message:
            lang === 'en'
              ? `${b.nomePuntoVendita} · ${b.categoriaMerceologica} Size ${b.taglia}: ${b.azioneBuyer} (${b.venduto0112Pz} sold vs ${b.sellInPz} loaded).`
              : lang === 'ru'
                ? `${b.nomePuntoVendita} · ${b.categoriaMerceologica} Р-р ${b.taglia}: ${b.azioneBuyer} (${b.venduto0112Pz} продано при ${b.sellInPz} в поставке).`
                : `${b.nomePuntoVendita} · ${b.categoriaMerceologica} Tg ${b.taglia}: ${b.azioneBuyer} (${b.venduto0112Pz} venduti vs ${b.sellInPz} caricati).`,
        });
      } else if (
        b.sellInPz > 0 &&
        b.sellInPz <= 3 &&
        b.nuovaCurvaConsigliataPct >= 40
      ) {
        anomalies.push({
          id: `b-${bIdx}-${b.codiceNegozio}-${b.categoriaMerceologica}-${b.scalaTaglie}-${b.taglia}`,
          codiceNegozio: b.codiceNegozio,
          nomePuntoVendita: b.nomePuntoVendita,
          categoriaMerceologica: b.categoriaMerceologica,
          scalaTaglie: b.scalaTaglie,
          taglia: b.taglia,
          sellInPz: b.sellInPz,
          vendutoPz: b.venduto0112Pz,
          azioneBuyer: b.azioneBuyer,
          severity: 'warning',
          kind: 'low_sample',
          message:
            lang === 'en'
              ? `${b.nomePuntoVendita} · ${b.categoriaMerceologica} Size ${b.taglia} (${b.scalaTaglie}): micro sample (${b.sellInPz} pcs) with recommended peak ${b.nuovaCurvaConsigliataPct}% — do not auto-scale.`
              : lang === 'ru'
                ? `${b.nomePuntoVendita} · ${b.categoriaMerceologica} Р-р ${b.taglia} (${b.scalaTaglie}): микро-выборка (${b.sellInPz} шт) с пиком ${b.nuovaCurvaConsigliataPct}% — не масштабировать авто.`
                : `${b.nomePuntoVendita} · ${b.categoriaMerceologica} Tg ${b.taglia} (${b.scalaTaglie}): campione micro (${b.sellInPz} pz) con picco consigliato ${b.nuovaCurvaConsigliataPct}% — non scalare automaticamente.`,
        });
      }
    }
  }

  // Executive KPIs
  const totalOrderedUnits = allGroups.reduce((s, g) => s + g.orderUnits, 0);
  const totalOrderedValue = allGroups.reduce((s, g) => s + g.orderValue, 0);
  const totalHistoricalSellIn = allGroups.reduce(
    (s, g) => s + g.historicalSellInUnits,
    0,
  );
  const globalAlignmentScore =
    totalOrderedUnits > 0
      ? Number(
          (
            allGroups.reduce(
              (s, g) => s + g.alignmentScore * g.orderUnits,
              0,
            ) / totalOrderedUnits
          ).toFixed(1),
        )
      : 100;

  let overBuyingUnits = 0;
  let overBuyingValue = 0;
  let underBuyingUnits = 0;
  let underBuyingValue = 0;
  let conflictCount = 0;
  let alignedRowsCount = 0;

  for (const r of allAuditRows) {
    const unitVal =
      r.quantitaOrdineCaricato > 0 && r.valoreStimatoOrdine > 0
        ? r.valoreStimatoOrdine / r.quantitaOrdineCaricato
        : totalOrderedUnits > 0
          ? totalOrderedValue / totalOrderedUnits
          : 0;
    const azLow = r.azioneBuyer.toLowerCase();
    const isLowSo = r.sellOutPct !== null && r.sellOutPct < 45;
    const isHighSo =
      r.sellOutPct !== null &&
      r.mediaCategoriaSellOutPct !== null &&
      r.sellOutPct >= r.mediaCategoriaSellOutPct;

    if (
      r.deltaPezzi > 0 &&
      (r.status === 'sovra_ordinato' || azLow.startsWith('tagliare') || isLowSo)
    ) {
      overBuyingUnits += r.deltaPezzi;
      overBuyingValue += r.deltaPezzi * unitVal;
    }
    if (
      r.deltaPezzi < 0 &&
      (r.status === 'sotto_ordinato' ||
        azLow.startsWith('aumentare') ||
        isHighSo)
    ) {
      const miss = Math.abs(r.deltaPezzi);
      underBuyingUnits += miss;
      underBuyingValue += miss * unitVal;
    }
    if (r.conflictType !== 'none') conflictCount++;
    if (r.status === 'allineato') alignedRowsCount++;
  }

  const storeMap = new Map<string, string>();
  const catSet = new Set<string>();
  const scaleSet = new Set<string>();
  for (const g of allGroups) {
    storeMap.set(g.codiceNegozio, g.nomePuntoVendita);
    catSet.add(g.categoriaMerceologica);
    scaleSet.add(g.scalaTaglie);
  }

  return {
    mode: isStandalone ? 'standalone' : 'benchmark',
    rows: allAuditRows,
    groups: allGroups.sort((a, b) => a.alignmentScore - b.alignmentScore),
    matrixCells,
    storeList: Array.from(storeMap.entries()).map(([code, name]) => ({
      code,
      name,
    })),
    categoryList: Array.from(catSet),
    scaleList: Array.from(scaleSet),
    anomalies,
    kpis: {
      totalOrderedUnits,
      totalOrderedValue,
      totalHistoricalSellIn,
      globalAlignmentScore,
      overBuyingUnits,
      overBuyingValue,
      underBuyingUnits,
      underBuyingValue,
      conflictCount,
      alignedRowsCount,
      totalRowsCount: allAuditRows.length,
    },
  };
}

export function exportAuditReportCsv(
  audit: AuditAnalysisResult,
  benchmarkFileName: string,
  lang: PmLang = 'it',
) {
  const headers =
    lang === 'en'
      ? [
          'Audit_Mode',
          'Reference_Benchmark',
          'Store_Code',
          'Store_Name',
          'Category',
          'Size_Scale',
          'Size',
          'Hist_Sell_In_Pcs',
          'Sold_01_12_Pcs',
          'Sell_Out_Pct',
          'Historical_Curve_Pct',
          'Recommended_Curve_Pct',
          'Historical_Buyer_Action',
          'Uploaded_Order_Pcs',
          'Order_Share_Pct',
          'Ideal_Pcs',
          'Delta_Pcs',
          'Variance_vs_Recomm_pp',
          'Audit_Status',
          'Suggested_Action',
          'Conflict',
          'Stock_Anomaly',
        ]
      : lang === 'ru'
        ? [
            'Режим_Аудита',
            'Эталон_Бенчмарк',
            'Код_Магазина',
            'Магазин',
            'Категория',
            'Шкала_Размеров',
            'Размер',
            'История_Sell_In_Шт',
            'Продано_01_12_Шт',
            'Sell_Out_Проц',
            'Ист_Кривая_Проц',
            'Реком_Кривая_Проц',
            'Действие_Байера_1_12',
            'Заказ_Шт',
            'Доля_Заказа_Проц',
            'Идеал_Шт',
            'Дельта_Шт',
            'Отклонение_п_п',
            'Статус_Аудита',
            'Рекомендация',
            'Конфликт',
            'Аномалия_Стока',
          ]
        : [
            'Modalita_Audit',
            'Benchmark_Riferimento',
            'Codice_Negozio',
            'Nome_Punto_Vendita',
            'Categoria_Merceologica',
            'Scala_Taglie',
            'Taglia',
            'Sell_In_Storico_Pz',
            'Venduto_01_12_Pz',
            'Sell_Out_Pct',
            'Curva_Storica_Pct',
            'Curva_Consigliata_Pct',
            'Azione_Buyer_Storica',
            'Qta_Ordine_Caricato_Pz',
            'Quota_Ordine_Pct',
            'Pezzi_Ideali',
            'Delta_Pezzi',
            'Scostamento_vs_Consigliata_pp',
            'Stato_Audit',
            'Azione_Suggerita',
            'Conflitto',
            'Anomalia_Stock',
          ];

  const escapeCsv = (v: unknown) => {
    const s = String(v ?? '');
    return /[;"\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  };

  const statusText = (st: AuditRowStatus) =>
    st === 'allineato'
      ? lang === 'en'
        ? 'Aligned'
        : lang === 'ru'
          ? 'В норме'
          : 'Allineato'
      : st === 'sovra_ordinato'
        ? lang === 'en'
          ? 'Over-Ordered'
          : lang === 'ru'
            ? 'Перезаказ'
            : 'Sovra-ordinato'
        : lang === 'en'
          ? 'Under-Ordered'
          : lang === 'ru'
            ? 'Недозаказ'
            : 'Sotto-ordinato';

  const lines = [headers.join(';')];
  for (const r of audit.rows) {
    lines.push(
      [
        audit.mode === 'benchmark'
          ? lang === 'en'
            ? 'Historical 1/12'
            : lang === 'ru'
              ? 'История 1/12'
              : 'Storico 1/12'
          : 'Stand-Alone',
        benchmarkFileName ||
          (lang === 'en'
            ? 'Internal Gaussian'
            : lang === 'ru'
              ? 'Кривая Гаусса'
              : 'Interno Gaussiano'),
        r.codiceNegozio,
        r.nomePuntoVendita,
        r.categoriaMerceologica,
        r.scalaTaglie,
        r.taglia,
        r.sellInStorico,
        r.vendutoStorico,
        r.sellOutPct !== null ? r.sellOutPct.toFixed(1).replace('.', ',') : 'ND',
        r.curvaStoricaPct.toFixed(1).replace('.', ','),
        r.curvaConsigliataPct.toFixed(1).replace('.', ','),
        r.azioneBuyer,
        r.quantitaOrdineCaricato,
        r.quotaOrdinePct.toFixed(1).replace('.', ','),
        r.pezziIdeali,
        r.deltaPezzi,
        r.scostamentoConsigliataPp.toFixed(1).replace('.', ','),
        statusText(r.status),
        r.suggestedAction,
        r.conflictReason ?? '',
        r.anomalyReason ?? '',
      ]
        .map(escapeCsv)
        .join(';'),
    );
  }

  const csvContent = `\uFEFF${lines.join('\r\n')}`;
  if (typeof document === 'undefined' || typeof URL === 'undefined') return;
  const blob = new Blob([csvContent], {type: 'text/csv;charset=utf-8;'});
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `audit-curva-taglie-${new Date().toISOString().slice(0, 10)}.csv`;
  a.rel = 'noopener';
  a.style.display = 'none';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}

export async function exportAuditReportXlsx(
  audit: AuditAnalysisResult,
  benchmarkFileName: string,
  lang: PmLang = 'it',
) {
  const wb = new ExcelJS.Workbook();

  const statusText = (st: AuditRowStatus) =>
    st === 'allineato'
      ? lang === 'en'
        ? 'Aligned'
        : lang === 'ru'
          ? 'В норме'
          : 'Allineato'
      : st === 'sovra_ordinato'
        ? lang === 'en'
          ? 'Over-Ordered'
          : lang === 'ru'
            ? 'Перезаказ'
            : 'Sovra-ordinato'
        : lang === 'en'
          ? 'Under-Ordered'
          : lang === 'ru'
            ? 'Недозаказ'
            : 'Sotto-ordinato';

  // Sheet 1: Executive Summary
  const wsExec = wb.addWorksheet(
    lang === 'en'
      ? 'Executive Summary'
      : lang === 'ru'
        ? 'Сводка'
        : 'Riepilogo Executive',
  );
  wsExec.columns = [
    {
      header:
        lang === 'en'
          ? 'Audit Metric'
          : lang === 'ru'
            ? 'Метрика аудита'
            : 'Metrica Audit',
      key: 'metric',
      width: 42,
    },
    {
      header: lang === 'en' ? 'Value' : lang === 'ru' ? 'Значение' : 'Valore',
      key: 'value',
      width: 32,
    },
  ];
  wsExec.getRow(1).font = {bold: true, color: {argb: 'FFFBF9F5'}};
  wsExec.getRow(1).fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: {argb: 'FF1B2A4A'},
  };
  wsExec.addRows([
    {
      metric:
        lang === 'en'
          ? 'Audit Mode'
          : lang === 'ru'
            ? 'Режим анализа'
            : 'Modalità Analisi',
      value:
        audit.mode === 'benchmark'
          ? lang === 'en'
            ? `Historical Benchmark (${benchmarkFileName})`
            : lang === 'ru'
              ? `Историческое сравнение (${benchmarkFileName})`
              : `Confronto Storico (${benchmarkFileName})`
          : lang === 'en'
            ? 'Stand-Alone (Internal Gaussian Curve)'
            : lang === 'ru'
              ? 'Автономный режим (Кривая Гаусса)'
              : 'Stand-Alone (Curva Gaussiana Interna)',
    },
    {
      metric:
        lang === 'en'
          ? 'Total Uploaded Order Units'
          : lang === 'ru'
            ? 'Всего заказано (шт)'
            : 'Totale Pezzi Ordine Caricato',
      value: audit.kpis.totalOrderedUnits,
    },
    {
      metric:
        lang === 'en'
          ? 'Reference Historical Sell-In Units'
          : lang === 'ru'
            ? 'Исторический Sell-In (шт)'
            : 'Storico Sell-In Pz di Riferimento',
      value: audit.kpis.totalHistoricalSellIn,
    },
    {
      metric:
        lang === 'en'
          ? 'Global Alignment Score (%)'
          : lang === 'ru'
            ? 'Глобальный индекс соответствия (%)'
            : 'Indice Globale di Allineamento (%)',
      value: `${audit.kpis.globalAlignmentScore.toFixed(1)}%`,
    },
    {
      metric:
        lang === 'en'
          ? 'Over-Buying Risk (Excess Units)'
          : lang === 'ru'
            ? 'Риск перезаказа (излишек шт)'
            : 'Rischio Over-buying (Pezzi in Eccesso)',
      value: audit.kpis.overBuyingUnits,
    },
    {
      metric:
        lang === 'en'
          ? 'Under-Buying / Stock-Out Risk (Missing Units)'
          : lang === 'ru'
            ? 'Риск дефицита (нехватка шт)'
            : 'Rischio Under-buying / Stock-out (Pezzi Mancanti)',
      value: audit.kpis.underBuyingUnits,
    },
    {
      metric:
        lang === 'en'
          ? 'Buyer Action Conflicts'
          : lang === 'ru'
            ? 'Конфликты с действием байера'
            : 'Conflitti vs Azione Buyer',
      value: audit.kpis.conflictCount,
    },
    {
      metric:
        lang === 'en'
          ? 'Stock / TRANSFER / Low-Sample Anomalies'
          : lang === 'ru'
            ? 'Аномалии стока / TRANSFER / малые выборки'
            : 'Anomalie Stock / TRANSFER / Campioni Ridotti',
      value: audit.anomalies.length,
    },
  ]);

  // Sheet 2: Store x Category Matrix
  const wsMatrix = wb.addWorksheet(
    lang === 'en'
      ? 'Store x Category'
      : lang === 'ru'
        ? 'Магазин x Категория'
        : 'Matrice Negozio x Categoria',
  );
  wsMatrix.columns = [
    {header: lang === 'en' ? 'Store Code' : lang === 'ru' ? 'Код магазина' : 'Codice Negozio', key: 'code', width: 16},
    {header: lang === 'en' ? 'Store Name' : lang === 'ru' ? 'Магазин' : 'Punto Vendita', key: 'name', width: 28},
    {header: lang === 'en' ? 'Category' : lang === 'ru' ? 'Категория' : 'Categoria', key: 'cat', width: 22},
    {header: lang === 'en' ? 'Order Pcs' : lang === 'ru' ? 'Заказ шт' : 'Pz Ordine', key: 'units', width: 12},
    {header: lang === 'en' ? 'Hist. Sell-In' : lang === 'ru' ? 'Ист. Sell-In' : 'Storico Sell-In', key: 'hist', width: 14},
    {header: 'Alignment Score %', key: 'score', width: 18},
    {header: lang === 'en' ? 'Over-Buying Pcs' : lang === 'ru' ? 'Перезаказ шт' : 'Over-Buying Pz', key: 'over', width: 15},
    {header: lang === 'en' ? 'Under-Buying Pcs' : lang === 'ru' ? 'Недозаказ шт' : 'Under-Buying Pz', key: 'under', width: 16},
    {header: lang === 'en' ? 'Conflicts' : lang === 'ru' ? 'Конфликты' : 'Conflitti', key: 'conf', width: 12},
  ];
  wsMatrix.getRow(1).font = {bold: true, color: {argb: 'FFFBF9F5'}};
  wsMatrix.getRow(1).fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: {argb: 'FF1B2A4A'},
  };
  for (const m of audit.matrixCells) {
    wsMatrix.addRow({
      code: m.codiceNegozio,
      name: m.nomePuntoVendita,
      cat: m.categoriaMerceologica,
      units: m.orderUnits,
      hist: m.historicalSellInUnits,
      score: Number(m.alignmentScore.toFixed(1)),
      over: m.overBuyUnits,
      under: m.underBuyUnits,
      conf: m.conflictCount,
    });
  }

  // Sheet 3: Detailed Audit Size Grid
  const wsDetail = wb.addWorksheet(
    lang === 'en'
      ? 'Size Audit Detail'
      : lang === 'ru'
        ? 'Детализация размеров'
        : 'Dettaglio Taglie Audit',
  );
  wsDetail.columns = [
    {header: lang === 'en' ? 'Store' : lang === 'ru' ? 'Магазин' : 'Negozio', key: 'store', width: 16},
    {header: lang === 'en' ? 'Store Name' : lang === 'ru' ? 'Точка продаж' : 'Punto Vendita', key: 'storeName', width: 26},
    {header: lang === 'en' ? 'Category' : lang === 'ru' ? 'Категория' : 'Categoria', key: 'cat', width: 20},
    {header: lang === 'en' ? 'Size Scale' : lang === 'ru' ? 'Шкала размеров' : 'Scala Taglie', key: 'scale', width: 22},
    {header: lang === 'en' ? 'Size' : lang === 'ru' ? 'Размер' : 'Taglia', key: 'size', width: 10},
    {header: lang === 'en' ? 'Hist. Sell-In' : lang === 'ru' ? 'Ист. Sell-In' : 'Sell-In Storico', key: 'sellIn', width: 14},
    {header: 'Sell-Out % (1/12)', key: 'sellOut', width: 16},
    {header: lang === 'en' ? 'Historical %' : lang === 'ru' ? 'История %' : 'Curva Storica %', key: 'histPct', width: 16},
    {header: lang === 'en' ? 'Recommended %' : lang === 'ru' ? 'Рекоменд. %' : 'Curva Consigliata %', key: 'consPct', width: 18},
    {header: lang === 'en' ? 'Buyer Action (1/12)' : lang === 'ru' ? 'Действие байера (1/12)' : 'Azione Buyer (1/12)', key: 'azione', width: 22},
    {header: lang === 'en' ? 'Ord. Qty' : lang === 'ru' ? 'Заказ шт' : 'Qtà Ordine', key: 'ordQty', width: 12},
    {header: lang === 'en' ? 'Order Share %' : lang === 'ru' ? 'Доля заказа %' : 'Quota Ordine %', key: 'ordPct', width: 15},
    {header: lang === 'en' ? 'Ideal Pcs' : lang === 'ru' ? 'Идеал шт' : 'Pezzi Ideali', key: 'idealQty', width: 13},
    {header: lang === 'en' ? 'Delta Pcs' : lang === 'ru' ? 'Дельта шт' : 'Delta Pz', key: 'deltaPz', width: 11},
    {header: lang === 'en' ? 'Var. vs Recomm (pp)' : lang === 'ru' ? 'Откл. (п.п.)' : 'Scost. Consigliata (pp)', key: 'scost', width: 20},
    {header: lang === 'en' ? 'Audit Status' : lang === 'ru' ? 'Статус аудита' : 'Stato Audit', key: 'stato', width: 16},
    {header: lang === 'en' ? 'Suggested Action' : lang === 'ru' ? 'Рекомендация' : 'Azione Suggerita', key: 'sug', width: 28},
    {header: lang === 'en' ? 'Conflict' : lang === 'ru' ? 'Конфликт' : 'Conflitto', key: 'conflict', width: 36},
  ];
  wsDetail.getRow(1).font = {bold: true, color: {argb: 'FFFBF9F5'}};
  wsDetail.getRow(1).fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: {argb: 'FF1B2A4A'},
  };

  for (const r of audit.rows) {
    const row = wsDetail.addRow({
      store: r.codiceNegozio,
      storeName: r.nomePuntoVendita,
      cat: r.categoriaMerceologica,
      scale: r.scalaTaglie,
      size: r.taglia,
      sellIn: r.sellInStorico,
      sellOut: r.sellOutPct !== null ? `${r.sellOutPct.toFixed(1)}%` : 'ND',
      histPct: Number(r.curvaStoricaPct.toFixed(1)),
      consPct: Number(r.curvaConsigliataPct.toFixed(1)),
      azione: r.azioneBuyer,
      ordQty: r.quantitaOrdineCaricato,
      ordPct: Number(r.quotaOrdinePct.toFixed(1)),
      idealQty: r.pezziIdeali,
      deltaPz: r.deltaPezzi,
      scost: Number(r.scostamentoConsigliataPp.toFixed(1)),
      stato: statusText(r.status),
      sug: r.suggestedAction,
      conflict: r.conflictReason ?? '',
    });

    const statoCell = row.getCell('stato');
    statoCell.font = {
      bold: true,
      color: {
        argb:
          r.status === 'allineato'
            ? 'FF15803D'
            : r.status === 'sovra_ordinato'
              ? 'FFB91C1C'
              : 'FFB45309',
      },
    };
  }

  const buf = await wb.xlsx.writeBuffer();
  if (typeof document === 'undefined' || typeof URL === 'undefined') return;
  const blob = new Blob([buf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `audit-curva-taglie-${new Date().toISOString().slice(0, 10)}.xlsx`;
  a.rel = 'noopener';
  a.style.display = 'none';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}
