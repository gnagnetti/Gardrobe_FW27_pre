import ExcelJS from 'exceljs';
import Papa from 'papaparse';
import * as XLSX from 'xlsx';
import type {
  OrderRow,
  OrderStats,
  RefRow,
  SellOutColumnMap,
  SellOutParsedDataset,
} from '../types/garderobe';
import {expandScientificNotation, resolveTruthItemPhoto} from './defaultItemPhotos';
import {DEFAULT_LOOK_PHOTOS} from './defaultLookPhotos';
import {resolveMacroAnalisi} from './macroAnalisiDb';

export const STORAGE_KEY = 'garderobe.reference.v1';
export const REF_LOCK_STORAGE_KEY = 'garderobe.reference.locked.v1';

const REF_IDB_NAME = 'garderobe-permanent-db';
const REF_IDB_STORE = 'reference';
const REF_IDB_KEY = 'rows';

function openRefIdb(): Promise<IDBDatabase | null> {
  if (typeof indexedDB === 'undefined') return Promise.resolve(null);
  return new Promise((resolve) => {
    try {
      const req = indexedDB.open(REF_IDB_NAME, 1);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(REF_IDB_STORE)) {
          db.createObjectStore(REF_IDB_STORE);
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
}

export async function savePermanentReferenceRows(
  rows: RefRow[],
): Promise<boolean> {
  let savedLocal = false;
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(rows));
    savedLocal = true;
  } catch {
    // Fallback to IndexedDB when large CSV exceeds localStorage quota
  }

  let savedIdb = false;
  const db = await openRefIdb();
  if (db) {
    savedIdb = await new Promise<boolean>((resolve) => {
      try {
        const tx = db.transaction(REF_IDB_STORE, 'readwrite');
        tx.objectStore(REF_IDB_STORE).put(rows, REF_IDB_KEY);
        tx.oncomplete = () => {
          db.close();
          resolve(true);
        };
        tx.onerror = () => {
          db.close();
          resolve(false);
        };
      } catch {
        db.close();
        resolve(false);
      }
    });
  }

  if (savedLocal || savedIdb) {
    try {
      localStorage.setItem(REF_LOCK_STORAGE_KEY, '1');
    } catch {
      // ignore
    }
    return true;
  }
  return false;
}

export async function loadPermanentReferenceRows(): Promise<{
  locked: boolean;
  rows: RefRow[];
}> {
  let locked = false;
  try {
    locked = localStorage.getItem(REF_LOCK_STORAGE_KEY) === '1';
  } catch {
    return {locked: false, rows: []};
  }
  if (!locked) return {locked: false, rows: []};

  try {
    const saved = localStorage.getItem(STORAGE_KEY);
    if (saved) {
      const parsed = normalizeRefRows(JSON.parse(saved) as RefRow[]);
      if (parsed.length > 0) return {locked: true, rows: parsed};
    }
  } catch {
    // try IndexedDB fallback
  }

  const db = await openRefIdb();
  if (db) {
    const idbRows = await new Promise<RefRow[] | null>((resolve) => {
      try {
        const tx = db.transaction(REF_IDB_STORE, 'readonly');
        const req = tx.objectStore(REF_IDB_STORE).get(REF_IDB_KEY);
        req.onsuccess = () => {
          const val = Array.isArray(req.result) ? (req.result as RefRow[]) : null;
          db.close();
          resolve(val);
        };
        req.onerror = () => {
          db.close();
          resolve(null);
        };
      } catch {
        db.close();
        resolve(null);
      }
    });
    if (idbRows && idbRows.length > 0) {
      return {locked: true, rows: normalizeRefRows(idbRows)};
    }
  }

  return {locked: true, rows: []};
}

export async function clearPermanentReferenceRows(): Promise<void> {
  try {
    localStorage.removeItem(REF_LOCK_STORAGE_KEY);
    localStorage.removeItem(STORAGE_KEY);
  } catch {
    // ignore
  }
  const db = await openRefIdb();
  if (db) {
    await new Promise<void>((resolve) => {
      try {
        const tx = db.transaction(REF_IDB_STORE, 'readwrite');
        tx.objectStore(REF_IDB_STORE).delete(REF_IDB_KEY);
        tx.oncomplete = () => {
          db.close();
          resolve();
        };
        tx.onerror = () => {
          db.close();
          resolve();
        };
      } catch {
        db.close();
        resolve();
      }
    });
  }
}

const ACCESSORY_KEYWORDS = [
  'borsa',
  'borse',
  'cintura',
  'calzature',
  'scarpa',
  'scarpe',
  'orecchino',
  'bracciale',
  'collana',
  'anello',
  'foulard',
  'sciarpa',
  'cappello',
  'occhiali',
  'guanti',
  'gioiell',
  'accessor',
  'spilla',
  'portafoglio',
];

export const cleanStr = (v: unknown): string => String(v ?? '').trim();

export const normalizeDigits = (v: string): string =>
  expandScientificNotation(v).replace(/\D/g, '').replace(/^0+/, '');

export function extractColorDigitsFromLabel(raw: string): string {
  const s = cleanStr(raw);
  if (!s) return '';
  const parenMatch = s.match(/\((\d[\d\s]*)\)\s*$/);
  if (parenMatch?.[1]) {
    return normalizeDigits(parenMatch[1]);
  }
  return normalizeDigits(s);
}

export const normalizeAlphaNum = (v: string): string =>
  v.trim().toUpperCase().replace(/^0+/, '');

export const normalizeToken = (v: string): string =>
  v.trim().toLowerCase().replace(/\s+/g, ' ');

export function sanitizeImageUrl(v: unknown): string {
  let s = cleanStr(v).replace(/^["']+|["']+$/g, '');
  if (!s || s.startsWith('#')) return '';
  if (s.startsWith('//')) s = `https:${s}`;
  if (/^227pre\.netlify\.app\//i.test(s)) {
    s = `https://${s}`;
  }
  if (/^https?:\/\/227pre\.netlify\.app\/227pre\//i.test(s)) {
    s = s.replace(
      /^(https?:\/\/227pre\.netlify\.app)\/227pre\//i,
      '$1/',
    );
  }
  if (
    /^https?:\/\//i.test(s) ||
    s.startsWith('/src/assets/') ||
    s.startsWith('data:image/') ||
    s.startsWith('blob:')
  ) {
    return /^https?:\/\//i.test(s) ? s.replace(/ /g, '%20') : s;
  }
  return '';
}

export const formatEuro = (v: number): string =>
  `€ ${Math.round(v).toLocaleString('it-IT')}`;

export function normalizeLookId(v: unknown): string {
  const s = cleanStr(v).replace(/^look\s*/i, '').trim();
  if (!s) return '';
  return s.replace(/^0+(?=\d)/, '');
}

export function normalizeRefRows(rows: RefRow[]): RefRow[] {
  return rows.map((row) => {
    const look = normalizeLookId(row.look) || cleanStr(row.look);
    const lookPhoto =
      sanitizeImageUrl(row.lookPhoto) ||
      (look ? DEFAULT_LOOK_PHOTOS[look] ?? '' : '');
    const truthPhoto = resolveTruthItemPhoto({
      key: row.key,
      styleNumber: row.styleNumber || row.rawStyleNumber,
      colorDigits: row.key.split('|')[1] || row.rawColorCode,
      altColorCode: normalizeDigits(row.colorCode),
      styleName: row.model,
    });
    const resolvedMacro = resolveMacroAnalisi({
      explicitMacro: row.macroAnalisi,
      explicitSub: row.sottogruppo,
      styleNumber: row.styleNumber,
      rawStyleNumber: row.rawStyleNumber,
      colorDigits: row.key.split('|')[1] || row.rawColorCode,
      altColorCode: normalizeDigits(row.colorCode),
      key: row.key,
      styleName: row.model,
      specifica: row.specifica,
      isAccessory: row.isAccessory,
    });
    return {
      ...row,
      look,
      photo: truthPhoto || sanitizeImageUrl(row.photo),
      lookPhoto,
      macroAnalisi: resolvedMacro.macroAnalisi || undefined,
      sottogruppo: resolvedMacro.sottogruppo || undefined,
    };
  });
}

export function isNumericColorToken(raw: string): boolean {
  const s = raw.trim();
  if (!s) return true;
  return /^[0-9.,+\-\s]+(?:e[+\-]?\d+)?$/i.test(s);
}

export function pickDescriptiveColorLabel(
  rawColorCode: string,
  rawColorName: string,
): string {
  const code = cleanStr(rawColorCode);
  const name = cleanStr(rawColorName);
  // In JOOR exports Color Code holds the descriptive text (e.g. "Prugna(2421)")
  // while Color Name is often a numeric/scientific ID ("2,421E+11").
  if (code && /[a-zA-ZÀ-ÿ]/.test(code)) return code;
  if (name && !isNumericColorToken(name)) return name;
  return code || name;
}

function detectCsvDelimiter(csvText: string): string {
  const firstLine = csvText.split(/\r?\n/).find((line) => line.trim().length > 0) ?? '';
  const semicolons = (firstLine.match(/;/g) ?? []).length;
  const commas = (firstLine.match(/,/g) ?? []).length;
  const tabs = (firstLine.match(/\t/g) ?? []).length;
  if (semicolons >= commas && semicolons >= tabs && semicolons > 0) return ';';
  if (tabs > commas && tabs > 0) return '\t';
  if (commas > 0) return ',';
  return ';';
}

export function parseReferenceCsv(csvText: string): RefRow[] {
  const cleanedCsv = csvText.replace(/^\uFEFF/, '');
  const delimiter = detectCsvDelimiter(cleanedCsv);
  const parsed = Papa.parse<Record<string, unknown>>(cleanedCsv, {
    delimiter,
    header: true,
    skipEmptyLines: true,
    transformHeader: (header) => header.replace(/^\uFEFF/, '').trim(),
  });

  const rows: RefRow[] = [];
  let lastGr = '';
  const photoByModel = new Map<string, string>();
  const lookPhotoByLook = new Map<string, string>();

  const pickField = (
    row: Record<string, unknown>,
    candidates: string[],
  ): string => {
    for (const key of candidates) {
      if (row[key] !== undefined && row[key] !== null) {
        const val = cleanStr(row[key]);
        if (val) return val;
      }
    }
    const lowerMap = new Map(
      Object.entries(row).map(([k, v]) => [k.replace(/^\uFEFF/, '').trim().toLowerCase(), v]),
    );
    for (const key of candidates) {
      const val = cleanStr(lowerMap.get(key.toLowerCase()));
      if (val) return val;
    }
    return '';
  };

  for (const row of parsed.data) {
    const model = pickField(row, [
      'modello',
      'nome_modello',
      'nome modello',
      'Model',
      'Model Name',
      'Style Name',
    ]);
    const look = normalizeLookId(
      pickField(row, ['nr_modello', 'Look', 'nr modello', 'n_modello', 'look_number']),
    );
    const rawIdentifier = pickField(row, ['Identifier', 'identifier']);
    const rawIdJoor = pickField(row, ['ID Joor', 'id_joor', 'IDJoor', 'Style Number', 'Joor Style ID']);
    const rawLookPhoto = sanitizeImageUrl(
      pickField(row, [
        'fotolook',
        'FotoLook',
        'Foto Look',
        'foto look',
        'foto_look',
        'lookPhoto',
        'Look Photo',
        'look_photo',
      ]),
    );

    if (look && rawLookPhoto && !lookPhotoByLook.has(look)) {
      lookPhotoByLook.set(look, rawLookPhoto);
    }

    if (!model && !rawIdJoor && !rawIdentifier) continue;

    const gr = pickField(row, ['GR', 'Garderobe', 'gr']) || lastGr;
    lastGr = gr;

    const [rawStyle = '', splitRawColor = ''] = (rawIdentifier || rawIdJoor).split(/\|+|;\|+/);
    const rawFoto = pickField(row, ['Foto', 'Photo', 'Image', 'foto', 'Style Image URL_1']);
    const isFotoUrl = /^(https?:\/\/|\/\/|data:|blob:|\/)/i.test(rawFoto);
    const rawColor =
      splitRawColor || (!isFotoUrl && rawFoto ? rawFoto.replace(/^\|+/, '') : '');
    const styleNumber = normalizeDigits(rawStyle);
    const rawStyleNumber = normalizeAlphaNum(rawStyle);
    const rawColorCodeField = pickField(row, ['Color Code', 'Color #']);
    const rawColorNameField = pickField(row, ['colore', 'Color', 'Colore', 'Color Name']);
    const colorDisplay = pickDescriptiveColorLabel(rawColorCodeField, rawColorNameField);
    const colorDigits =
      normalizeDigits(rawColor) ||
      normalizeDigits(rawColorNameField) ||
      normalizeDigits(rawColorCodeField);
    const rawColorCode =
      normalizeAlphaNum(rawColor) ||
      normalizeAlphaNum(rawColorCodeField) ||
      normalizeAlphaNum(rawColorNameField);
    const specifica = pickField(row, [
      'specifica',
      'Specifica',
      'Silhouette',
      'Category2',
      'Category',
    ]);
    const photo =
      resolveTruthItemPhoto({
        identifier: rawIdentifier,
        idJoor: rawIdJoor,
        foto: rawFoto,
        styleNumber,
        colorDigits,
        altColorCode: rawColorCode,
        key: `${styleNumber}|${colorDigits}`,
        styleName: model,
      }) || sanitizeImageUrl(rawFoto);

    if (photo && !photoByModel.has(model)) {
      photoByModel.set(model, photo);
    }

    const styleTag = pickField(row, [
      'Style Tags',
      'StyleTags',
      'StyleTag',
      'Style Tag',
      'styletag',
      'Tags',
      'Tag',
      'tag',
    ]);

    const drop = pickField(row, [
      'Drop',
      'Vestibilità',
      'Vestibilita',
      'Fit',
      'Linea',
    ]);

    const explicitMacro = pickField(row, [
      'Macro Analisi',
      'MacroAnalisi',
      'macro_analisi',
      'Macro',
    ]);
    const explicitSub = pickField(row, [
      'Sottogruppo',
      'sottogruppo',
      'Subgroup',
    ]);
    const isAccessory = ACCESSORY_KEYWORDS.some((kw) =>
      specifica.toLowerCase().includes(kw),
    );
    const resolvedMacro = resolveMacroAnalisi({
      explicitMacro,
      explicitSub,
      joorStyleId: rawIdJoor && !rawIdJoor.includes('|') ? rawIdJoor : undefined,
      styleNumber,
      rawStyleNumber,
      colorDigits,
      altColorCode: rawColorCode,
      key: `${styleNumber}|${colorDigits}`,
      styleName: model,
      specifica,
      isAccessory,
    });

    const resolvedLookPhoto =
      rawLookPhoto || (look ? DEFAULT_LOOK_PHOTOS[look] ?? '' : '');

    rows.push({
      gr,
      look,
      model,
      specifica,
      colorCode: colorDisplay,
      styleNumber,
      rawStyleNumber,
      rawColorCode,
      key: `${styleNumber}|${colorDigits}`,
      order: Number(pickField(row, ['ordinamento', 'Order', 'Ordinamento'])) || 99,
      photo,
      lookPhoto: resolvedLookPhoto,
      isAccessory,
      styleTag,
      drop: drop || undefined,
      macroAnalisi: resolvedMacro.macroAnalisi || undefined,
      sottogruppo: resolvedMacro.sottogruppo || undefined,
    });
  }

  for (const row of rows) {
    if (!row.photo) {
      row.photo = photoByModel.get(row.model) ?? '';
    }
    if (!row.lookPhoto && row.look) {
      row.lookPhoto =
        lookPhotoByLook.get(row.look) ?? DEFAULT_LOOK_PHOTOS[row.look] ?? '';
    }
  }

  return rows;
}

function normalizeHeaderLabel(h: string): string {
  return h.replace(/\s+/g, ' ').trim().toLowerCase();
}

function findHeaderIndex(
  headers: string[],
  candidates: string[],
  excludeIndices: number[] = [],
): number {
  const excluded = new Set(excludeIndices);
  const lowered = headers.map(normalizeHeaderLabel);
  for (const name of candidates) {
    const target = name.toLowerCase();
    const idx = lowered.findIndex((h, i) => !excluded.has(i) && h === target);
    if (idx >= 0) return idx;
  }
  for (const name of candidates) {
    const target = name.toLowerCase();
    const idx = lowered.findIndex(
      (h, i) =>
        !excluded.has(i) &&
        (h.startsWith(`${target} (`) || h.startsWith(`${target}:`)),
    );
    if (idx >= 0) return idx;
  }
  return -1;
}

export function parseNumericValue(raw: unknown): number {
  if (typeof raw === 'number') return Number.isFinite(raw) ? raw : 0;
  if (raw === null || raw === undefined) return 0;
  let s = String(raw).replace(/\u00A0/g, ' ').trim();
  if (!s) return 0;

  let negative = false;
  if (/^\(.*\)$/.test(s)) {
    negative = true;
    s = s.slice(1, -1).trim();
  }

  s = s.replace(/[^\d.,+\-]/g, '');
  if (!s || s === '-' || s === '+') return 0;

  if (s.startsWith('-')) {
    negative = !negative;
    s = s.slice(1);
  } else if (s.startsWith('+')) {
    s = s.slice(1);
  }
  s = s.replace(/[+\-]/g, '');
  if (!s) return 0;

  const hasComma = s.includes(',');
  const hasDot = s.includes('.');

  if (hasComma && hasDot) {
    const lastComma = s.lastIndexOf(',');
    const lastDot = s.lastIndexOf('.');
    if (lastComma > lastDot) {
      // European: 1.234,56
      s = s.replace(/\./g, '').replace(',', '.');
    } else {
      // US: 1,234.56
      s = s.replace(/,/g, '');
    }
  } else if (hasComma) {
    if (/^\d{1,3}(,\d{3})+$/.test(s)) {
      s = s.replace(/,/g, '');
    } else {
      s = s.replace(/,/g, '.');
    }
  } else if (hasDot) {
    if (/^\d{1,3}(\.\d{3})+$/.test(s)) {
      s = s.replace(/\./g, '');
    }
  }

  const parsed = Number(s);
  if (!Number.isFinite(parsed)) return 0;
  return negative ? -parsed : parsed;
}

function readCellRaw(
  sheet: XLSX.WorkSheet,
  rowIdx: number,
  colIdx: number,
  rowArr: unknown[],
): unknown {
  if (colIdx < 0) return null;
  const val = rowArr[colIdx];
  if (val !== null && val !== undefined && String(val).trim() !== '') {
    return val;
  }
  const addr = XLSX.utils.encode_cell({r: rowIdx, c: colIdx});
  const cell = sheet[addr] as XLSX.CellObject | undefined;
  if (!cell) return val;
  if (cell.v !== undefined && cell.v !== null && String(cell.v).trim() !== '') {
    return cell.v;
  }
  return cell.w ?? val;
}

function extractUrlFromCell(
  sheet: XLSX.WorkSheet,
  rowIdx: number,
  colIdx: number,
  rawCellVal: unknown,
): string {
  const direct = sanitizeImageUrl(rawCellVal);
  if (direct) return direct;

  if (colIdx < 0) return '';
  const addr = XLSX.utils.encode_cell({r: rowIdx, c: colIdx});
  const cell = sheet[addr] as XLSX.CellObject | undefined;
  if (!cell) return '';

  if (cell.l?.Target) {
    const fromLink = sanitizeImageUrl(cell.l.Target);
    if (fromLink) return fromLink;
  }

  if (typeof cell.f === 'string') {
    const match = cell.f.match(/HYPERLINK\s*\(\s*"([^"]+)"/i);
    if (match?.[1]) {
      const fromFormula = sanitizeImageUrl(match[1]);
      if (fromFormula) return fromFormula;
    }
  }

  if (typeof cell.v === 'string') {
    const fromVal = sanitizeImageUrl(cell.v);
    if (fromVal) return fromVal;
  }

  return '';
}

let activeEmbeddedBlobUrls: string[] = [];

function revokeUrlList(urls: string[]) {
  for (const url of urls) {
    try {
      URL.revokeObjectURL(url);
    } catch {
      // ignore
    }
  }
}

export function revokeEmbeddedBlobUrls() {
  revokeUrlList(activeEmbeddedBlobUrls);
  activeEmbeddedBlobUrls = [];
}

function replaceActiveEmbeddedBlobUrls(nextUrls: string[]) {
  revokeEmbeddedBlobUrls();
  activeEmbeddedBlobUrls = nextUrls;
}

function extractHtmlTableRowImages(buffer: ArrayBuffer): Map<number, string> {
  const byRow = new Map<number, string>();
  try {
    const headBytes = new Uint8Array(buffer.slice(0, 512));
    const head = new TextDecoder('utf-8')
      .decode(headBytes)
      .replace(/^\uFEFF/, '')
      .trimStart();
    if (!head.startsWith('<')) return byRow;

    const html = new TextDecoder('utf-8').decode(buffer);
    const trMatches = html.match(/<tr\b[\s\S]*?<\/tr>/gi);
    if (!trMatches) return byRow;

    trMatches.forEach((trHtml, rowIdx) => {
      const imgMatch = trHtml.match(
        /<img\b[^>]*\bsrc\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+))/i,
      );
      const rawSrc = imgMatch?.[1] ?? imgMatch?.[2] ?? imgMatch?.[3] ?? '';
      if (!rawSrc) return;
      const decoded = rawSrc
        .replace(/&amp;/gi, '&')
        .replace(/&quot;/gi, '"')
        .replace(/&#39;/g, "'");
      const clean = sanitizeImageUrl(decoded);
      if (clean) {
        byRow.set(rowIdx, clean);
      }
    });
  } catch {
    // ignore HTML fallback errors
  }
  return byRow;
}

async function extractEmbeddedRowImages(
  buffer: ArrayBuffer,
  imageColIdx: number,
  targetSheetName?: string,
): Promise<{byRow: Map<number, string>; createdUrls: string[]}> {
  const byRow = new Map<number, string>();
  const createdUrls: string[] = [];
  const headerBytes = new Uint8Array(buffer.slice(0, 2));
  if (headerBytes[0] !== 0x50 || headerBytes[1] !== 0x4b) {
    return {byRow, createdUrls};
  }
  try {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buffer);
    const ws =
      (targetSheetName ? wb.getWorksheet(targetSheetName) : undefined) ??
      wb.worksheets.find((s) => s.name.trim().toLowerCase() === 'ag-grid') ??
      wb.worksheets[0];
    if (!ws) return {byRow, createdUrls};

    const images = ws.getImages();
    if (!images.length) return {byRow, createdUrls};

    for (const img of images) {
      const tl = img.range?.tl as
        | {nativeRow?: number; row?: number; nativeCol?: number; col?: number}
        | undefined;
      if (!tl) continue;

      const rowIdx = Math.round(
        typeof tl.nativeRow === 'number' ? tl.nativeRow : tl.row ?? -1,
      );
      const colIdx = Math.round(
        typeof tl.nativeCol === 'number' ? tl.nativeCol : tl.col ?? -1,
      );
      if (rowIdx < 0) continue;
      if (imageColIdx >= 0 && colIdx >= 0 && Math.abs(colIdx - imageColIdx) > 1) {
        if (byRow.has(rowIdx)) continue;
      }

      const media = wb.getImage(Number(img.imageId));
      if (!media?.buffer) continue;

      const ext = (media.extension || 'png').toLowerCase();
      const mime = ext === 'jpg' || ext === 'jpeg' ? 'image/jpeg' : `image/${ext}`;
      const bytes =
        media.buffer instanceof ArrayBuffer
          ? new Uint8Array(media.buffer)
          : new Uint8Array(media.buffer as Uint8Array);
      const blob = new Blob([bytes], {type: mime});
      const blobUrl = URL.createObjectURL(blob);
      createdUrls.push(blobUrl);

      if (!byRow.has(rowIdx) || colIdx === imageColIdx) {
        byRow.set(rowIdx, blobUrl);
      }
    }
  } catch (err) {
    console.warn('[garderobe] Embedded image scan skipped:', err);
  }
  return {byRow, createdUrls};
}

const ORDER_HEADER_KEYS = new Set([
  'style number',
  'style #',
  'style code',
  'style name',
  'units',
  'qty',
  'quantity',
  'extended wholesale',
  'total wholesale',
  'color code',
  'modello',
  'quantità',
]);

function countOrderHeaderMatches(row: unknown[]): number {
  let matches = 0;
  for (const cell of row) {
    const label = normalizeHeaderLabel(String(cell ?? ''));
    if (!label) continue;
    for (const key of ORDER_HEADER_KEYS) {
      if (
        label === key ||
        label.startsWith(`${key} (`) ||
        label.startsWith(`${key}:`)
      ) {
        matches++;
        break;
      }
    }
  }
  return matches;
}

function findOrderHeaderRowIndex(rawRows: unknown[][]): number {
  let singleMatchIdx = -1;
  for (let r = 0; r < Math.min(40, rawRows.length); r++) {
    const matches = countOrderHeaderMatches(rawRows[r] ?? []);
    if (matches >= 2) return r;
    if (matches === 1 && singleMatchIdx < 0) singleMatchIdx = r;
  }
  return singleMatchIdx >= 0 ? singleMatchIdx : 0;
}

function extractRetailerFromFileName(fileName?: string): string {
  if (!fileName) return '';
  const base = fileName.replace(/\.[^.]+$/, '');
  const joorMatch = base.match(/Luisa[-_\s]Spagnoli[-_\s](.+)$/i);
  if (joorMatch?.[1]) {
    const cleaned = joorMatch[1]
      .replace(/__\d+__[a-f0-9]+$/i, '')
      .replace(/[_-]+/g, ' ')
      .trim();
    if (cleaned) return cleaned;
  }
  return '';
}

const CUSTOMER_NAME_LABELS_TIER1 = new Set([
  'customer name',
  'customer',
  'client name',
  'client',
  'cliente',
  'nome cliente',
  'ragione sociale',
  'company name',
  'company',
  'azienda',
  'account name',
  'account',
  'retailer name',
  'retailer',
  'business name',
  'sold to',
  'sold-to',
  'sold to name',
  'bill to',
  'bill-to',
  'billing name',
  'ship to',
  'ship-to',
  'shipping name',
  'nome punto vendita',
  'punto vendita',
  'customer details',
  'customer detail',
  'dettagli cliente',
]);

const CUSTOMER_NAME_LABELS_SECONDARY = new Set([
  'buyer name',
  'buyer',
  'store name',
  'store',
  'shop name',
  'shop',
]);

const CUSTOMER_NAME_LABELS_TIER2 = new Set([
  'name',
  'nome',
  'denominazione',
  'recipient',
  'destinatario',
]);

const COUNTRY_META_LABELS = new Set([
  'country',
  'ship country',
  'shipping country',
  'billing country',
  'bill country',
  'customer country',
  'client country',
  'market',
  'paese',
  'nazione',
  'area',
]);

const NON_CUSTOMER_VALUE_RE =
  /^(?:n\/?a|na|none|null|undefined|true|false|yes|no|si|sì|[-—–_]+)$/i;

const CUSTOMER_DETAILS_SECTION_RE =
  /^(?:customer\s*details?|client\s*details?|buyer\s*details?|dettagli\s*client[ei])$/i;

const KNOWN_META_FIELD_LABEL_RE =
  /^(?:customer(?:\s+(?:details?|name|code|id|number|po))?|client(?:\s+(?:details?|name|code|id))?|buyer(?:\s+(?:details?|name))?|retailer(?:\s+name)?|company(?:\s+name)?|account(?:\s+(?:name|code|id))?|cliente|nome(?:\s+cliente)?|name|ragione\s+sociale|country|ship\s*country|shipping\s*country|billing\s*country|market|paese|nazione|area|address|city|state|zip|postal(?:\s*code)?|email|e-mail|phone|tel|telephone|fax|vat|p\.?\s*iva|tax\s*id|currency|valuta|start\s*ship|complete\s*ship|linesheet|season(?:\s*year)?|event|order(?:\s*(?:id|number|#))?|po(?:\s*(?:number|#))?|notes?|comments?)$/i;

function isCustomerSectionHeading(label: string): boolean {
  return CUSTOMER_DETAILS_SECTION_RE.test(label);
}

function isUsableCustomerValue(raw: string): boolean {
  const s = raw.replace(/\s+/g, ' ').trim();
  if (!s || NON_CUSTOMER_VALUE_RE.test(s)) return false;
  if (KNOWN_META_FIELD_LABEL_RE.test(s.replace(/:$/, ''))) return false;
  return true;
}

export function extractCustomerDetailsFromRows(
  rawRows: unknown[][],
  maxScanRows = rawRows.length,
  options?: {isCustomerDetailsSheet?: boolean},
): {retailer: string; country: string} {
  let tier1Retailer = '';
  let secondaryRetailer = '';
  let tier2Retailer = '';
  let plainSectionRetailer = '';
  let country = '';
  let inCustomerSection = Boolean(options?.isCustomerDetailsSheet);
  let sectionStartRow = inCustomerSection ? 0 : -1;

  const limit = Math.min(rawRows.length, maxScanRows);
  for (let r = 0; r < limit; r++) {
    const row = rawRows[r] ?? [];
    const nonEmptyCells: Array<{c: number; val: string}> = [];
    for (let c = 0; c < row.length; c++) {
      const val = cleanStr(row[c]);
      if (val) nonEmptyCells.push({c, val});
    }
    if (nonEmptyCells.length === 0) continue;

    let rowStartedSection = false;

    for (let idx = 0; idx < nonEmptyCells.length; idx++) {
      const {c, val} = nonEmptyCells[idx];

      // Support single-cell "Label: Value" format inside metadata or Customer details
      const inlineColon = val.match(/^([^:]{2,40}):\s*(.+)$/);
      if (inlineColon) {
        const inlineLabel = normalizeHeaderLabel(inlineColon[1]);
        const inlineVal = inlineColon[2].trim();
        if (isCustomerSectionHeading(inlineLabel)) {
          inCustomerSection = true;
          sectionStartRow = r;
          rowStartedSection = true;
          if (!tier1Retailer && isUsableCustomerValue(inlineVal)) {
            tier1Retailer = inlineVal;
          }
          continue;
        }
        if (CUSTOMER_NAME_LABELS_TIER1.has(inlineLabel)) {
          if (!tier1Retailer && isUsableCustomerValue(inlineVal)) {
            tier1Retailer = inlineVal;
          }
          continue;
        }
        if (CUSTOMER_NAME_LABELS_SECONDARY.has(inlineLabel)) {
          if (!secondaryRetailer && isUsableCustomerValue(inlineVal)) {
            secondaryRetailer = inlineVal;
          }
          continue;
        }
        if (
          (inCustomerSection || options?.isCustomerDetailsSheet) &&
          CUSTOMER_NAME_LABELS_TIER2.has(inlineLabel)
        ) {
          if (!tier2Retailer && isUsableCustomerValue(inlineVal)) {
            tier2Retailer = inlineVal;
          }
          continue;
        }
        if (COUNTRY_META_LABELS.has(inlineLabel)) {
          if (!country && isUsableCustomerValue(inlineVal)) {
            country = inlineVal;
          }
          continue;
        }
      }

      const label = normalizeHeaderLabel(val).replace(/:$/, '');
      if (!label) continue;

      if (isCustomerSectionHeading(label)) {
        inCustomerSection = true;
        sectionStartRow = r;
        rowStartedSection = true;
        const nextInline = nonEmptyCells[idx + 1];
        if (
          nextInline &&
          nextInline.c <= c + 4 &&
          !tier1Retailer &&
          isUsableCustomerValue(nextInline.val)
        ) {
          tier1Retailer = nextInline.val;
        }
        continue;
      }

      const pickNextRowValue = (): string => {
        for (let k = idx + 1; k < nonEmptyCells.length; k++) {
          if (nonEmptyCells[k].c > c + 5) break;
          const candidate = nonEmptyCells[k].val;
          if (isUsableCustomerValue(candidate)) return candidate;
        }
        return '';
      };

      // Key-Value match on same row
      if (CUSTOMER_NAME_LABELS_TIER1.has(label)) {
        const found = pickNextRowValue();
        if (!tier1Retailer && found) {
          tier1Retailer = found;
          continue;
        }
        // Tabular header layout inside Customer details sheet (header on row r, value on row r+1)
        if (!tier1Retailer && options?.isCustomerDetailsSheet && r + 1 < limit) {
          const below = cleanStr((rawRows[r + 1] ?? [])[c]);
          if (isUsableCustomerValue(below)) tier1Retailer = below;
        }
      } else if (CUSTOMER_NAME_LABELS_SECONDARY.has(label)) {
        const found = pickNextRowValue();
        if (!secondaryRetailer && found) {
          secondaryRetailer = found;
          continue;
        }
        if (!secondaryRetailer && options?.isCustomerDetailsSheet && r + 1 < limit) {
          const below = cleanStr((rawRows[r + 1] ?? [])[c]);
          if (isUsableCustomerValue(below)) secondaryRetailer = below;
        }
      } else if (
        (inCustomerSection || options?.isCustomerDetailsSheet) &&
        CUSTOMER_NAME_LABELS_TIER2.has(label)
      ) {
        const found = pickNextRowValue();
        if (!tier2Retailer && found) {
          tier2Retailer = found;
          continue;
        }
        if (!tier2Retailer && options?.isCustomerDetailsSheet && r + 1 < limit) {
          const below = cleanStr((rawRows[r + 1] ?? [])[c]);
          if (isUsableCustomerValue(below)) tier2Retailer = below;
        }
      } else if (COUNTRY_META_LABELS.has(label)) {
        const found = pickNextRowValue();
        if (!country && found) {
          country = found;
          continue;
        }
        if (!country && options?.isCustomerDetailsSheet && r + 1 < limit) {
          const below = cleanStr((rawRows[r + 1] ?? [])[c]);
          if (isUsableCustomerValue(below)) country = below;
        }
      }
    }

    // Fallback: a single plain company name row immediately beneath "Customer details" heading
    if (
      !rowStartedSection &&
      inCustomerSection &&
      !plainSectionRetailer &&
      sectionStartRow >= 0 &&
      r <= sectionStartRow + 3 &&
      nonEmptyCells.length === 1
    ) {
      const candidate = nonEmptyCells[0].val;
      if (
        isUsableCustomerValue(candidate) &&
        !/@/.test(candidate) &&
        !/^\+?\d[\d\s\-().]{4,}$/.test(candidate)
      ) {
        plainSectionRetailer = candidate;
      }
    }
  }

  return {
    retailer: tier1Retailer || tier2Retailer || secondaryRetailer || plainSectionRetailer,
    country,
  };
}

export function extractCustomerDetailsFromWorkbook(
  wb: XLSX.WorkBook,
): {retailer: string; country: string} {
  const rankedSheets = wb.SheetNames
    .map((name) => {
      const norm = normalizeHeaderLabel(name);
      let score = 0;
      if (/^customer\s*details?$/.test(norm) || /^dettagli\s*client[ei]$/.test(norm)) {
        score = 3;
      } else if (
        /customer|client\s*detail|buyer\s*detail|dettagli\s*client/.test(norm)
      ) {
        score = 2;
      }
      return {name, score};
    })
    .filter((s) => s.score > 0)
    .sort((a, b) => b.score - a.score);

  let retailer = '';
  let country = '';
  for (const entry of rankedSheets) {
    const sheet = wb.Sheets[entry.name];
    if (!sheet) continue;
    const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
      header: 1,
      defval: null,
    });
    const meta = extractCustomerDetailsFromRows(rows, rows.length, {
      isCustomerDetailsSheet: true,
    });
    if (!retailer && meta.retailer) retailer = meta.retailer;
    if (!country && meta.country) country = meta.country;
    if (retailer && country) break;
  }

  return {retailer, country};
}

function extractOrderSheetMetadata(
  rawRows: unknown[][],
  headerRowIdx: number,
  fileName?: string,
  workbookCustomerMeta?: {retailer: string; country: string},
): {retailer: string; country: string} {
  const topMeta = extractCustomerDetailsFromRows(rawRows, headerRowIdx, {
    isCustomerDetailsSheet: false,
  });

  // Also scan bottom rows for a trailing "Customer details" block if top rows lacked retailer
  let bottomMeta: {retailer: string; country: string} = {retailer: '', country: ''};
  if (!workbookCustomerMeta?.retailer && !topMeta.retailer && rawRows.length > headerRowIdx + 1) {
    const hasFooterCustomerSection = rawRows
      .slice(headerRowIdx + 1)
      .some((row) =>
        (row ?? []).some((cell) =>
          isCustomerSectionHeading(normalizeHeaderLabel(cleanStr(cell)).replace(/:$/, '')),
        ),
      );
    if (hasFooterCustomerSection) {
      bottomMeta = extractCustomerDetailsFromRows(
        rawRows.slice(headerRowIdx + 1),
        60,
        {isCustomerDetailsSheet: false},
      );
    }
  }

  let retailer =
    workbookCustomerMeta?.retailer || topMeta.retailer || bottomMeta.retailer;
  const country =
    workbookCustomerMeta?.country || topMeta.country || bottomMeta.country;

  if (!retailer) {
    retailer = extractRetailerFromFileName(fileName);
  }

  return {retailer, country};
}

const SUMMARY_ROW_RE =
  /^(total|grand total|subtotal|sub-total|totale|totale generale|somma)$/i;

function parseOrderMatrix(
  rawRows: unknown[][],
  sheet?: XLSX.WorkSheet,
  embeddedByRow?: Map<number, string>,
  rowOffset = 0,
  options?: {
    fileName?: string;
    workbookCustomerMeta?: {retailer: string; country: string};
  },
): {
  rows: OrderRow[];
  stats: OrderStats;
} {
  const headerRowIdx = findOrderHeaderRowIndex(rawRows);
  const headers = (rawRows[headerRowIdx] ?? []).map((h) => String(h ?? ''));
  const sheetMeta = extractOrderSheetMetadata(
    rawRows,
    headerRowIdx,
    options?.fileName,
    options?.workbookCustomerMeta,
  );

  const readCell = (rowIdx: number, colIdx: number, rowArr: unknown[]): unknown =>
    sheet
      ? readCellRaw(sheet, rowIdx + rowOffset, colIdx, rowArr)
      : colIdx >= 0
        ? rowArr[colIdx]
        : null;

  const valueColIdx = findHeaderIndex(headers, [
    'Extended Wholesale',
    'Ext. Wholesale',
    'Ext Wholesale',
    'Net Extended Wholesale',
    'Total Wholesale',
    'Wholesale Total',
    'Final Total Wholesale',
    'Extended Price',
    'Total Value',
    'Total Amount',
    'Value',
    'Wholesale',
    'Amount',
    'Importo',
    'Valore',
    'Totale',
  ]);

  const col = {
    image: findHeaderIndex(headers, [
      'Image',
      'Style Image',
      'Style Image URL_1',
      'Photo',
      'Foto',
      'Image URL',
      'Picture',
    ]),
    styleName: findHeaderIndex(headers, [
      'Style Name',
      'Model',
      'Model Name',
      'Style',
      'Modello',
    ]),
    styleNumber: findHeaderIndex(headers, [
      'Style Number',
      'Style #',
      'Style Code',
      'ID Joor',
      'Joor Style ID',
      'Identifier',
    ]),
    colorName: findHeaderIndex(headers, ['Color Name', 'Color', 'Colore']),
    colorCode: findHeaderIndex(headers, ['Color Code', 'Color #']),
    units: findHeaderIndex(headers, [
      'Units',
      'Total Units',
      'Ordered Units',
      'Qty',
      'Quantity',
      'Qty Ordered',
      'Pcs',
      'Pieces',
      'Quantità',
      'Quantita',
      'Qta',
      'Pezzi',
    ]),
    value: valueColIdx,
    origValue: findHeaderIndex(headers, [
      'Original Ext. Wholesale',
      'Original Extended Wholesale',
      'Orig. Ext. Wholesale',
      'Original Wholesale',
      'Gross Wholesale',
    ]),
    unitPrice: findHeaderIndex(
      headers,
      [
        'Final Unit Cost',
        'Unit Wholesale',
        'Wholesale Price',
        'Wholesale Cost',
        'Unit Price',
        'Net Price',
        'Wholesale',
        'Price',
        'Prezzo',
        'Prezzo Unitario',
        'Costo',
      ],
      valueColIdx >= 0 ? [valueColIdx] : [],
    ),
    retailer: findHeaderIndex(headers, [
      'Customer Name',
      'Customer Details',
      'Retailer',
      'Customer',
      'Buyer',
      'Client Name',
      'Client',
      'Cliente',
      'Nome Cliente',
      'Company Name',
      'Company',
      'Account Name',
      'Account',
      'Ragione Sociale',
      'Retailer Name',
      'Buyer Name',
    ]),
    category: findHeaderIndex(headers, ['Category', 'Category1', 'Specifica']),
    subcategory: findHeaderIndex(headers, ['Subcategory', 'Category2', 'Silhouette']),
    country: findHeaderIndex(headers, ['Country', 'Area']),
    styleTag: findHeaderIndex(headers, [
      'Style Tags',
      'StyleTags',
      'Style Tag',
      'StyleTag',
      'Tags',
      'Tag',
    ]),
    drop: findHeaderIndex(headers, [
      'Drop',
      'Vestibilità',
      'Vestibilita',
      'Fit',
      'Linea',
    ]),
    macroAnalisi: findHeaderIndex(headers, [
      'Macro Analisi',
      'MacroAnalisi',
      'macro_analisi',
    ]),
    sottogruppo: findHeaderIndex(headers, [
      'Sottogruppo',
      'sottogruppo',
      'Subgroup',
    ]),
    size: findHeaderIndex(headers, [
      'Size',
      'Taglia',
      'Size Name',
      'Size Code',
      'Tg',
    ]),
    bulk: findHeaderIndex(headers, ['BULK', 'Bulk Qty', 'Bulk Units']),
  };

  // Detect horizontal size matrix columns (38/40 XS · 42/44 S · 46 M · 48 L · 50 XL + combined + footwear 34-49)
  const SIZE_HEADER_RE =
    /^(3[4-9]|4[0-9]|5[02468]|60|38[-/]40|42[-/]44|xxs|xs|xs[-/]s|s|s[-/]m|m|m[-/]l|ml|l|l[-/]xl|xl|xl[-/]xxl|xxl|xxxl|2xl|3xl|tu|os|u|unica|one\s*size)$/i;
  const sizeCols: Array<{idx: number; label: string}> = [];
  headers.forEach((h, idx) => {
    const clean = cleanStr(h).replace(/^size\s*/i, '');
    if (SIZE_HEADER_RE.test(clean)) {
      sizeCols.push({idx, label: clean.toUpperCase()});
    }
  });

  const rows: OrderRow[] = [];
  const imageByStyleColor = new Map<string, string>();
  const imageByStyle = new Map<string, string>();
  let fileRows = 0;
  let fileUnits = 0;
  let fileValue = 0;
  let skippedZeroRows = 0;

  for (let i = headerRowIdx + 1; i < rawRows.length; i++) {
    const r = rawRows[i] ?? [];
    if (
      r.every(
        (cell) => cell === null || cell === undefined || String(cell).trim() === '',
      )
    ) {
      continue;
    }

    const firstCell = cleanStr(readCell(i, 0, r));
    const rawStyleName = cleanStr(readCell(i, col.styleName, r)).replace(
      /\s+/g,
      ' ',
    );
    const rawStyleCell = cleanStr(readCell(i, col.styleNumber, r));
    const rawColorName = cleanStr(readCell(i, col.colorName, r));
    const rawColorCode = cleanStr(readCell(i, col.colorCode, r));

    // Skip footer/summary rows (e.g. JOOR Excel Order "Total" row) and non-item blank rows
    if (
      SUMMARY_ROW_RE.test(firstCell) ||
      SUMMARY_ROW_RE.test(rawStyleName) ||
      SUMMARY_ROW_RE.test(rawStyleCell) ||
      (!rawStyleName && !rawStyleCell && !rawColorName && !rawColorCode)
    ) {
      continue;
    }

    const singleSize = cleanStr(readCell(i, col.size, r)).toUpperCase();
    let sizeUnits: Record<string, number> | undefined;
    let sizeQtySum = 0;
    if (sizeCols.length > 0) {
      const map: Record<string, number> = {};
      for (const sc of sizeCols) {
        const qty = parseNumericValue(readCell(i, sc.idx, r));
        if (qty > 0) {
          map[sc.label] = (map[sc.label] ?? 0) + qty;
          sizeQtySum += qty;
        }
      }
      if (Object.keys(map).length > 0) sizeUnits = map;
    }
    const bulkQty =
      col.bulk >= 0 ? Math.max(0, parseNumericValue(readCell(i, col.bulk, r))) : 0;

    const rawUnits =
      col.units >= 0 ? parseNumericValue(readCell(i, col.units, r)) : 0;
    const units = rawUnits > 0 ? rawUnits : sizeQtySum + bulkQty;
    if (!sizeUnits && singleSize && units > 0) {
      sizeUnits = {[singleSize]: units};
    }

    const rawValueCell = readCell(i, col.value, r);
    const rawValue = col.value >= 0 ? parseNumericValue(rawValueCell) : 0;
    const rawOrigValue =
      col.origValue >= 0
        ? parseNumericValue(readCell(i, col.origValue, r))
        : 0;
    const rawUnitPrice =
      col.unitPrice >= 0
        ? parseNumericValue(readCell(i, col.unitPrice, r))
        : 0;
    const hasValueText = col.value >= 0 && cleanStr(rawValueCell) !== '';
    const fallbackValue =
      rawOrigValue ||
      (units > 0 && rawUnitPrice > 0 ? rawUnitPrice * units : 0);
    const value =
      hasValueText && (rawValue !== 0 || units === 0 || fallbackValue === 0)
        ? rawValue
        : fallbackValue || rawValue;
    const origValue = rawOrigValue || value;

    // Skip 0-unit catalog rows (common in JOOR Excel Order exports containing the full linesheet)
    if (units <= 0 && value <= 0) {
      skippedZeroRows++;
      continue;
    }

    fileRows++;
    fileUnits += units;
    fileValue += value;

    const [rawStyleStr = '', splitOrderColor = ''] =
      rawStyleCell.split(/\|+|;\|+/);
    const styleNumber = normalizeDigits(rawStyleStr);
    const rawStyleNumber = normalizeAlphaNum(rawStyleStr);
    const styleName = rawStyleName;

    const colorFromCode =
      extractColorDigitsFromLabel(splitOrderColor) ||
      extractColorDigitsFromLabel(rawColorCode);
    const colorFromName = extractColorDigitsFromLabel(rawColorName);
    const colorDigits = colorFromCode || colorFromName;
    const altColorCode = colorFromName || colorFromCode;
    const displayColorName = pickDescriptiveColorLabel(
      rawColorCode,
      rawColorName,
    ).replace(/\s+/g, ' ');

    const sheetRowIdx = i + rowOffset;
    const rawImageCell = readCell(i, col.image, r);
    const cellImg = sheet
      ? extractUrlFromCell(sheet, sheetRowIdx, col.image, rawImageCell)
      : sanitizeImageUrl(rawImageCell);
    const truthImg = resolveTruthItemPhoto({
      identifier: rawStyleCell.includes('|') ? rawStyleCell : undefined,
      idJoor: rawStyleStr,
      foto: splitOrderColor || rawColorCode || rawColorName,
      styleNumber,
      colorDigits,
      altColorCode,
      key: `${styleNumber}|${colorDigits}`,
      styleName,
    });
    const image = truthImg || cellImg || embeddedByRow?.get(sheetRowIdx) || '';

    const key = `${styleNumber}|${colorDigits}`;
    const styleColorTextKey = `${styleNumber || normalizeToken(rawStyleStr)}|${normalizeToken(displayColorName)}`;
    const styleKey = styleNumber || normalizeToken(rawStyleStr);

    if (image) {
      if (!imageByStyleColor.has(styleColorTextKey)) {
        imageByStyleColor.set(styleColorTextKey, image);
      }
      if (styleKey && !imageByStyle.has(styleKey)) {
        imageByStyle.set(styleKey, image);
      }
    }

    const dropVal = cleanStr(readCell(i, col.drop, r));
    const categoryVal = cleanStr(readCell(i, col.category, r)) || '—';
    const subcategoryVal = cleanStr(readCell(i, col.subcategory, r)) || '—';
    const resolvedMacro = resolveMacroAnalisi({
      explicitMacro: cleanStr(readCell(i, col.macroAnalisi, r)),
      explicitSub: cleanStr(readCell(i, col.sottogruppo, r)),
      styleNumber,
      rawStyleNumber,
      colorDigits,
      altColorCode,
      key,
      styleName,
      category: categoryVal,
      subcategory: subcategoryVal,
    });

    const rawRowRetailer = cleanStr(readCell(i, col.retailer, r));
    const rowRetailer =
      rawRowRetailer && !NON_CUSTOMER_VALUE_RE.test(rawRowRetailer)
        ? rawRowRetailer
        : '';
    const rawRowCountry = cleanStr(readCell(i, col.country, r));
    const rowCountry =
      rawRowCountry && !NON_CUSTOMER_VALUE_RE.test(rawRowCountry)
        ? rawRowCountry
        : '';

    rows.push({
      styleNumber,
      rawStyleNumber,
      colorCode: colorDigits,
      altColorCode,
      key,
      styleName,
      colorName: displayColorName,
      units,
      value,
      origValue,
      retailer: rowRetailer || sheetMeta.retailer || '—',
      category: categoryVal,
      subcategory: subcategoryVal,
      country: rowCountry || sheetMeta.country || '—',
      image,
      styleTag: cleanStr(readCell(i, col.styleTag, r)),
      drop: dropVal || undefined,
      macroAnalisi: resolvedMacro.macroAnalisi || undefined,
      sottogruppo: resolvedMacro.sottogruppo || undefined,
      sizeUnits,
    });
  }

  if (rows.length === 0 && skippedZeroRows > 0) {
    throw new Error(
      'Nessun articolo ordinato trovato nel file (tutte le righe hanno 0 pezzi).',
    );
  }

  // Backfill image across rows sharing the same Style Number + Color Name (or Style Number)
  for (const row of rows) {
    if (!row.image) {
      const styleColorTextKey = `${row.styleNumber || normalizeToken(row.styleName)}|${normalizeToken(row.colorName)}`;
      const styleKey = row.styleNumber || normalizeToken(row.styleName);
      row.image =
        imageByStyleColor.get(styleColorTextKey) ||
        imageByStyle.get(styleKey) ||
        '';
    }
  }

  return {
    rows,
    stats: {
      fileRows,
      parsedRows: rows.length,
      fileUnits,
      fileValue,
    },
  };
}

function isPlainTextSpreadsheetBuffer(buffer: ArrayBuffer): boolean {
  const bytes = new Uint8Array(buffer.slice(0, 512));
  if (bytes.length === 0) return false;
  // ZIP (.xlsx) or OLE2 BIFF (.xls) signatures
  if (bytes[0] === 0x50 && bytes[1] === 0x4b) return false;
  if (
    bytes[0] === 0xd0 &&
    bytes[1] === 0xcf &&
    bytes[2] === 0x11 &&
    bytes[3] === 0xe0
  ) {
    return false;
  }
  for (let i = 0; i < bytes.length; i++) {
    if (bytes[i] === 0) return false;
  }
  const head = new TextDecoder('utf-8').decode(bytes).replace(/^\uFEFF/, '').trimStart();
  if (head.startsWith('<')) return false;
  return head.includes(';') || head.includes('\t') || head.includes(',');
}

function pickBestOrderSheetName(wb: XLSX.WorkBook): string | undefined {
  const agGridSheet = wb.SheetNames.find(
    (s) => s.trim().toLowerCase() === 'ag-grid',
  );
  if (agGridSheet) return agGridSheet;

  for (const name of wb.SheetNames) {
    const sheet = wb.Sheets[name];
    if (!sheet) continue;
    const preview = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
      header: 1,
      defval: null,
      range: 0,
    });
    const topRows = preview.slice(0, 40);
    if (topRows.some((row) => countOrderHeaderMatches(row ?? []) >= 2)) {
      return name;
    }
  }
  return wb.SheetNames[0];
}

export async function parseOrderXlsx(
  buffer: ArrayBuffer,
  options?: {
    fileName?: string;
    preserveBlobUrls?: boolean;
    blobUrlSink?: string[];
  },
): Promise<{
  rows: OrderRow[];
  stats: OrderStats;
}> {
  if (isPlainTextSpreadsheetBuffer(buffer)) {
    const text = new TextDecoder('utf-8').decode(buffer);
    return parseOrderCsv(text, options);
  }

  const wb = XLSX.read(buffer, {type: 'array'});
  const workbookCustomerMeta = extractCustomerDetailsFromWorkbook(wb);
  const sheetName = pickBestOrderSheetName(wb);
  const sheet = sheetName ? wb.Sheets[sheetName] : undefined;
  if (!sheetName || !sheet) {
    throw new Error('Il file Excel ordine non contiene fogli validi.');
  }
  const rowOffset = sheet['!ref']
    ? XLSX.utils.decode_range(sheet['!ref']).s.r
    : 0;
  const rawRows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
    header: 1,
    defval: null,
  });

  const headerRowIdx = findOrderHeaderRowIndex(rawRows);
  const headers = (rawRows[headerRowIdx] ?? []).map((h) => String(h ?? ''));
  const imgColIdx = findHeaderIndex(headers, [
    'Image',
    'Style Image',
    'Style Image URL_1',
    'Photo',
    'Foto',
    'Image URL',
    'Picture',
  ]);
  const {byRow: embeddedByRow, createdUrls} = await extractEmbeddedRowImages(
    buffer,
    imgColIdx,
    sheetName,
  );

  if (embeddedByRow.size === 0) {
    const htmlImgByRow = extractHtmlTableRowImages(buffer);
    for (const [rIdx, url] of htmlImgByRow.entries()) {
      embeddedByRow.set(rIdx, url);
    }
  }

  let result: {rows: OrderRow[]; stats: OrderStats};
  try {
    result = parseOrderMatrix(rawRows, sheet, embeddedByRow, rowOffset, {
      fileName: options?.fileName,
      workbookCustomerMeta,
    });
  } catch (err) {
    revokeUrlList(createdUrls);
    throw err;
  }

  if (options?.preserveBlobUrls) {
    if (options.blobUrlSink) {
      options.blobUrlSink.push(...createdUrls);
    } else {
      activeEmbeddedBlobUrls.push(...createdUrls);
    }
  } else {
    replaceActiveEmbeddedBlobUrls(createdUrls);
  }
  return result;
}

export function parseOrderCsv(
  csvText: string,
  options?: {fileName?: string; preserveBlobUrls?: boolean},
): {
  rows: OrderRow[];
  stats: OrderStats;
} {
  const cleanedCsv = csvText.replace(/^\uFEFF/, '');
  const delimiter = detectCsvDelimiter(cleanedCsv);
  const parsed = Papa.parse<unknown[]>(cleanedCsv, {
    delimiter,
    header: false,
    skipEmptyLines: false,
  });
  const result = parseOrderMatrix(parsed.data ?? [], undefined, undefined, 0, {
    fileName: options?.fileName,
  });
  if (!options?.preserveBlobUrls) {
    revokeEmbeddedBlobUrls();
  }
  return result;
}

const PDF_COLOR_PARENS_RE =
  /([A-Za-zÀ-ÿ][A-Za-zÀ-ÿ0-9_'’-]*(?: (?! )[A-Za-zÀ-ÿ0-9_'’-]+)*)\s*\((\d{3,4}(?:\s+\d{3,4})*)\)/g;
const PDF_STYLE_NUM_RE = /\b(\d{5,7})\b/;
const PDF_KNOWN_COLOR_START_RE =
  /\b(?:var\s+(?:fondo|toni|galles)|var|pasta\s+tartarugata|nero|neropanna|fumo|blu|avio|celeste|grigio|stone|opale|beige|cammello|panna|bianco|crema|caramello|cappuccino|champagne|margarina|tortora|marrone|fango|marmotta|tabacco|gianduia|caff[eè]|cioccolato|cacao|cuoio|fondente|bronzo|tortuga|verde|muschio|oliva|bordeaux|prugna|susina|ruggine|rosa|cipria|arancio|rosso|senape|giallo|pesca|geometrico|oro|nickel|platino)\b/i;

export function parseOrderPdfLines(
  lines: string[],
  options?: {preserveBlobUrls?: boolean},
): {
  rows: OrderRow[];
  stats: OrderStats;
} {
  const rows: OrderRow[] = [];
  let fileRows = 0;
  let fileUnits = 0;
  let fileValue = 0;

  let currentRetailer = '—';
  let currentCountry = '—';
  let currentStyleNumber = '';
  let currentStyleName = '';
  let currentCategory = 'Apparel';

  const extractMetricsFromLine = (
    line: string,
    afterIdx = 0,
  ): {units: number; value: number} => {
    const tail = line.slice(afterIdx);
    let value = 0;
    const prefixCurr = tail.match(/(?:€|\bEUR\b|\$|\bUSD\b)\s*([\d.,]+)/i);
    const suffixCurr = tail.match(/([\d.,]+)\s*(?:€|\bEUR\b|\$|\bUSD\b)/i);
    if (prefixCurr) {
      value = parseNumericValue(prefixCurr[1]);
    } else if (suffixCurr) {
      value = parseNumericValue(suffixCurr[1]);
    }

    let units = 0;
    const explicitUnits = tail.match(
      /(?:Units|Qty|Total\s*Units|Pcs|Qta|Pezzi)\s*[:\-]?\s*(\d+)/i,
    );
    if (explicitUnits) {
      units = parseNumericValue(explicitUnits[1]);
    } else {
      const cleanedTail = tail.replace(/\(\d{3,4}(?:\s+\d{3,4})*\)/g, ' ');
      const nums = cleanedTail.match(/\b\d{1,5}(?:[.,]\d{2})?\b/g) ?? [];
      const ints: number[] = [];
      const decimals: number[] = [];
      for (const n of nums) {
        const val = parseNumericValue(n);
        if (/[.,]\d{2}$/.test(n)) decimals.push(val);
        else if (val > 0 && val < 50000) ints.push(val);
      }
      if (!value && decimals.length > 0) {
        value = decimals[decimals.length - 1];
      }
      if (ints.length > 0) {
        units = ints[0];
      }
      if (!value && ints.length >= 2) {
        value = ints[ints.length - 1];
      }
    }
    return {units, value};
  };

  let inCustomerDetailsBlock = false;
  let customerSectionLinesLeft = 0;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].replace(/\t/g, '  ').trim();
    if (!line) {
      inCustomerDetailsBlock = false;
      continue;
    }

    const customerHeadingMatch = line.match(
      /^(?:Customer\s*details?|Client\s*details?|Buyer\s*details?|Dettagli\s*client[ei])(?:\s*[:\-]\s*(.+))?$/i,
    );
    if (customerHeadingMatch) {
      inCustomerDetailsBlock = true;
      customerSectionLinesLeft = 8;
      const inlineClient = customerHeadingMatch[1]?.trim();
      if (inlineClient && isUsableCustomerValue(inlineClient)) {
        currentRetailer = inlineClient;
      }
      continue;
    }

    const retailerMatch = line.match(
      /^(?:Retailer(?:\s*Name)?|Buyer(?:\s*Name)?|Customer(?:\s*Name)?|Client(?:\s*Name)?|Company(?:\s*Name)?|Account(?:\s*Name)?|Ragione\s*Sociale|Cliente)\s*[:\-]\s*(.+)$/i,
    );
    if (retailerMatch) {
      const val = retailerMatch[1].trim();
      if (isUsableCustomerValue(val)) currentRetailer = val;
      continue;
    }

    if (inCustomerDetailsBlock && customerSectionLinesLeft > 0) {
      customerSectionLinesLeft--;
      const genericNameMatch = line.match(/^(?:Name|Nome|Denominazione)\s*[:\-]\s*(.+)$/i);
      if (genericNameMatch) {
        const val = genericNameMatch[1].trim();
        if (isUsableCustomerValue(val)) currentRetailer = val;
        continue;
      }
      if (
        currentRetailer === '—' &&
        !line.includes(':') &&
        !PDF_STYLE_NUM_RE.test(line) &&
        !/@/.test(line) &&
        !/^\+?\d[\d\s\-().]{4,}$/.test(line) &&
        isUsableCustomerValue(line)
      ) {
        currentRetailer = line;
        continue;
      }
    }

    const countryMatch = line.match(
      /^(?:Country|Ship\s*Country|Shipping\s*Country|Billing\s*Country|Area|Paese|Nazione)\s*[:\-]\s*(.+)$/i,
    );
    if (countryMatch) {
      currentCountry = countryMatch[1].trim();
      continue;
    }

    const styleLineMatch = line.match(
      /(?:Style(?:\s*(?:#|Number|No\.?))?\s*[:\-]?\s*)?(\d{5,7})\b/i,
    );
    const colorMatches = [...line.matchAll(PDF_COLOR_PARENS_RE)];
    const labeledColorMatch = line.match(
      /^(?:Color(?:\s*Code)?|Colore)\s*[:\-]\s*(.+)$/i,
    );

    if (styleLineMatch && !colorMatches.length && !labeledColorMatch) {
      const candidateNum = styleLineMatch[1];
      const before = line.slice(0, styleLineMatch.index ?? 0).trim();
      const after = line
        .slice((styleLineMatch.index ?? 0) + styleLineMatch[0].length)
        .replace(/^[\s\-–:|]+/, '')
        .trim();
      if (PDF_STYLE_NUM_RE.test(candidateNum)) {
        currentStyleNumber = candidateNum;
        currentStyleName = after || before || currentStyleName || `Style ${candidateNum}`;
      }
      continue;
    }

    if (colorMatches.length > 0) {
      for (const m of colorMatches) {
        let rawColorPrefix = m[1].trim();
        let colorOffset = m.index ?? 0;
        const localStyleMatch = line.match(PDF_STYLE_NUM_RE);
        const stNum = localStyleMatch ? localStyleMatch[1] : currentStyleNumber;

        // If style number and color sit on the same single-spaced line (e.g. "10142 Cappotto Verde Oliva(0302)"),
        // split preceding garment model words into styleName and keep from the first color/variant keyword onward.
        if (localStyleMatch && colorMatches.length === 1) {
          const colorKwMatch = rawColorPrefix.match(PDF_KNOWN_COLOR_START_RE);
          if (colorKwMatch && (colorKwMatch.index ?? 0) > 0) {
            const extraStyleWords = rawColorPrefix.slice(0, colorKwMatch.index).trim();
            rawColorPrefix = rawColorPrefix.slice(colorKwMatch.index).trim();
            colorOffset += colorKwMatch.index ?? 0;
            if (extraStyleWords) {
              currentStyleName = extraStyleWords;
            }
          }
        }

        const fullColorText = `${rawColorPrefix}(${m[2].trim()})`;
        if (localStyleMatch) {
          currentStyleNumber = stNum;
          const prefixName = line
            .slice(0, localStyleMatch.index ?? 0)
            .trim();
          const betweenName = line
            .slice((localStyleMatch.index ?? 0) + localStyleMatch[0].length, colorOffset)
            .replace(/^[\s\-–:|]+/, '')
            .trim();
          if (betweenName) currentStyleName = betweenName;
          else if (prefixName) currentStyleName = prefixName;
        }

        let {units, value} = extractMetricsFromLine(
          line,
          (m.index ?? 0) + m[0].length,
        );
        if (units === 0 && value === 0 && i + 1 < lines.length) {
          const nextMetrics = extractMetricsFromLine(lines[i + 1], 0);
          units = nextMetrics.units;
          value = nextMetrics.value;
        }

        const styleNumber = normalizeDigits(stNum);
        const colorDigits = normalizeDigits(m[2]);
        const key = `${styleNumber}|${colorDigits}`;
        const truthImg = resolveTruthItemPhoto({
          styleNumber,
          colorDigits,
          altColorCode: colorDigits,
          key,
          styleName: currentStyleName,
        });

        fileRows++;
        fileUnits += units;
        fileValue += value;

        const resolvedMacro = resolveMacroAnalisi({
          styleNumber,
          rawStyleNumber: normalizeAlphaNum(stNum),
          colorDigits,
          altColorCode: colorDigits,
          key,
          styleName: currentStyleName,
          category: currentCategory,
        });

        rows.push({
          styleNumber,
          rawStyleNumber: normalizeAlphaNum(stNum),
          colorCode: colorDigits,
          altColorCode: colorDigits,
          key,
          styleName: currentStyleName || (stNum ? `Style ${stNum}` : 'Articolo PDF'),
          colorName: fullColorText,
          units,
          value,
          origValue: value,
          retailer: currentRetailer,
          category: currentCategory,
          subcategory: '—',
          country: currentCountry,
          image: truthImg,
          styleTag: '',
          macroAnalisi: resolvedMacro.macroAnalisi || undefined,
          sottogruppo: resolvedMacro.sottogruppo || undefined,
        });
      }
      continue;
    }

    if (labeledColorMatch && currentStyleNumber) {
      const colorRaw = labeledColorMatch[1].trim();
      const colorText = colorRaw.replace(/\s+(?:Units|Qty|Total|€|\$).*$/i, '').trim();
      let {units, value} = extractMetricsFromLine(line, 0);
      if (units === 0 && value === 0 && i + 1 < lines.length) {
        const nextMetrics = extractMetricsFromLine(lines[i + 1], 0);
        units = nextMetrics.units;
        value = nextMetrics.value;
      }
      const parensDigits = colorText.match(/\((\d{3,4}(?:\s+\d{3,4})*)\)/)?.[1] ?? '';
      const colorDigits = normalizeDigits(parensDigits || colorText);
      const styleNumber = normalizeDigits(currentStyleNumber);
      const key = `${styleNumber}|${colorDigits}`;

      fileRows++;
      fileUnits += units;
      fileValue += value;

      const resolvedMacro = resolveMacroAnalisi({
        styleNumber,
        rawStyleNumber: normalizeAlphaNum(currentStyleNumber),
        colorDigits,
        altColorCode: colorDigits,
        key,
        styleName: currentStyleName,
        category: currentCategory,
      });

      rows.push({
        styleNumber,
        rawStyleNumber: normalizeAlphaNum(currentStyleNumber),
        colorCode: colorDigits,
        altColorCode: colorDigits,
        key,
        styleName: currentStyleName || `Style ${currentStyleNumber}`,
        colorName: colorText,
        units,
        value,
        origValue: value,
        retailer: currentRetailer,
        category: currentCategory,
        subcategory: '—',
        country: currentCountry,
        image: resolveTruthItemPhoto({
          styleNumber,
          colorDigits,
          altColorCode: colorDigits,
          key,
          styleName: currentStyleName,
        }),
        styleTag: '',
        macroAnalisi: resolvedMacro.macroAnalisi || undefined,
        sottogruppo: resolvedMacro.sottogruppo || undefined,
      });
    } else if (/^(?:Category|Categoria)\s*[:\-]\s*(.+)$/i.test(line)) {
      const catMatch = line.match(/^(?:Category|Categoria)\s*[:\-]\s*(.+)$/i);
      if (catMatch) currentCategory = catMatch[1].trim();
    }
  }

  return {
    rows,
    stats: {
      fileRows,
      parsedRows: rows.length,
      fileUnits,
      fileValue,
    },
  };
}

export async function parseOrderPdf(buffer: ArrayBuffer): Promise<{
  rows: OrderRow[];
  stats: OrderStats;
}> {
  const pdfjs =
    typeof window !== 'undefined'
      ? await import('pdfjs-dist')
      : await import('pdfjs-dist/legacy/build/pdf.mjs');

  if (typeof window !== 'undefined' && !pdfjs.GlobalWorkerOptions.workerSrc) {
    const workerMod = await import('pdfjs-dist/build/pdf.worker.min.mjs?url');
    pdfjs.GlobalWorkerOptions.workerSrc = workerMod.default;
  }

  const loadingTask = pdfjs.getDocument({
    data: new Uint8Array(buffer),
    useWorkerFetch: false,
  });
  const pdf = await loadingTask.promise;
  const allLines: string[] = [];

  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    const content = await page.getTextContent();
    const byLineY: Array<{
      y: number;
      items: Array<{x: number; width: number; str: string}>;
    }> = [];

    for (const item of content.items) {
      if (!('str' in item) || !item.str) continue;
      const tr = item.transform as number[] | undefined;
      const x = tr?.[4] ?? 0;
      const y = tr?.[5] ?? 0;
      const width = 'width' in item && typeof item.width === 'number' ? item.width : 0;
      let bucket = byLineY.find((b) => Math.abs(b.y - y) <= 3);
      if (!bucket) {
        bucket = {y, items: []};
        byLineY.push(bucket);
      }
      bucket.items.push({x, width, str: item.str});
    }

    byLineY.sort((a, b) => b.y - a.y);
    for (const lineBucket of byLineY) {
      lineBucket.items.sort((a, b) => a.x - b.x);
      let joined = '';
      let prevEnd = -1;
      for (const it of lineBucket.items) {
        if (prevEnd >= 0) {
          const gap = it.x - prevEnd;
          joined += gap > 8 ? '  ' : ' ';
        }
        joined += it.str;
        prevEnd = it.x + it.width;
      }
      const text = joined.trim();
      if (text) allLines.push(text);
    }
  }

  const result = parseOrderPdfLines(allLines, {preserveBlobUrls: true});
  if (result.rows.length === 0) {
    throw new Error('Nessuna riga stile/colore JOOR trovata nel PDF.');
  }
  revokeEmbeddedBlobUrls();
  return result;
}

export async function parseOrderFile(
  file: File,
  options?: {preserveBlobUrls?: boolean; blobUrlSink?: string[]},
): Promise<{
  rows: OrderRow[];
  stats: OrderStats;
}> {
  const lower = file.name.toLowerCase();
  const parseOpts = {
    fileName: file.name,
    preserveBlobUrls: options?.preserveBlobUrls ?? false,
    blobUrlSink: options?.blobUrlSink,
  };
  if (lower.endsWith('.csv') || lower.endsWith('.txt') || lower.endsWith('.tsv')) {
    return parseOrderCsv(await file.text(), parseOpts);
  }
  if (lower.endsWith('.pdf')) {
    return parseOrderPdf(await file.arrayBuffer());
  }
  return parseOrderXlsx(await file.arrayBuffer(), parseOpts);
}

export async function parseOrderXlsBatch(files: File[]): Promise<{
  rows: OrderRow[];
  stats: OrderStats;
  fileCount: number;
  retailers: string[];
}> {
  if (!files.length) {
    throw new Error('Seleziona almeno un file ordine (.xls, .xlsx o .csv).');
  }
  if (files.length > 4) {
    throw new Error('Puoi caricare al massimo 4 file ordine alla volta.');
  }

  const batchBlobUrls: string[] = [];
  const mergedRows: OrderRow[] = [];
  const mergedStats: OrderStats = {
    fileRows: 0,
    parsedRows: 0,
    fileUnits: 0,
    fileValue: 0,
  };
  const retailerSet = new Set<string>();

  try {
    for (const file of files) {
      let parsed: {rows: OrderRow[]; stats: OrderStats};
      try {
        parsed = await parseOrderFile(file, {
          preserveBlobUrls: true,
          blobUrlSink: batchBlobUrls,
        });
      } catch (err) {
        const msg = err instanceof Error ? err.message : 'Formato file non valido.';
        throw new Error(`${file.name}: ${msg}`);
      }
      if (parsed.rows.length === 0) {
        throw new Error(`${file.name}: nessuna riga ordine valida trovata.`);
      }
      for (const row of parsed.rows) {
        mergedRows.push(row);
        const r = row.retailer?.trim();
        if (r && r !== '—') retailerSet.add(r);
      }
      mergedStats.fileRows += parsed.stats.fileRows;
      mergedStats.parsedRows += parsed.stats.parsedRows;
      mergedStats.fileUnits += parsed.stats.fileUnits;
      mergedStats.fileValue += parsed.stats.fileValue;
    }
  } catch (err) {
    revokeUrlList(batchBlobUrls);
    throw err;
  }

  replaceActiveEmbeddedBlobUrls(batchBlobUrls);

  return {
    rows: mergedRows,
    stats: mergedStats,
    fileCount: files.length,
    retailers: [...retailerSet].sort((a, b) => a.localeCompare(b)),
  };
}

function guessSellOutColumn(headers: string[], candidates: string[]): string {
  const lowered = headers.map((h) => normalizeHeaderLabel(h));
  for (const c of candidates) {
    const idx = lowered.indexOf(c.toLowerCase());
    if (idx >= 0) return headers[idx];
  }
  for (const c of candidates) {
    const target = c.toLowerCase();
    const idx = lowered.findIndex(
      (h) => h.includes(target),
    );
    if (idx >= 0) return headers[idx];
  }
  return '';
}

export async function parseSellOutSpreadsheet(
  file: File,
): Promise<SellOutParsedDataset> {
  const lower = file.name.toLowerCase();
  let rawObjects: Array<Record<string, unknown>> = [];
  let headers: string[] = [];

  if (lower.endsWith('.csv') || lower.endsWith('.txt')) {
    const text = (await file.text()).replace(/^\uFEFF/, '');
    const delimiter = detectCsvDelimiter(text);
    const parsed = Papa.parse<Record<string, unknown>>(text, {
      delimiter,
      header: true,
      skipEmptyLines: true,
      transformHeader: (h) => h.replace(/^\uFEFF/, '').trim(),
    });
    headers = (parsed.meta.fields ?? []).filter(Boolean);
    rawObjects = parsed.data;
  } else {
    const buffer = await file.arrayBuffer();
    const wb = XLSX.read(buffer, {type: 'array'});
    const sheetName = wb.SheetNames[0];
    const sheet = sheetName ? wb.Sheets[sheetName] : undefined;
    if (!sheetName || !sheet) {
      throw new Error('Il file Excel Sell-Out non contiene fogli validi.');
    }
    const matrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
      header: 1,
      defval: '',
    });
    let headerIdx = 0;
    for (let r = 0; r < Math.min(15, matrix.length); r++) {
      const nonEmpty = (matrix[r] ?? []).filter((c) => cleanStr(c) !== '');
      if (nonEmpty.length >= 3) {
        headerIdx = r;
        break;
      }
    }
    headers = (matrix[headerIdx] ?? []).map((h, idx) => cleanStr(h) || `Col ${idx + 1}`);
    for (let r = headerIdx + 1; r < matrix.length; r++) {
      const arr = matrix[r] ?? [];
      if (arr.every((c) => cleanStr(c) === '')) continue;
      const obj: Record<string, unknown> = {};
      headers.forEach((h, idx) => {
        obj[h] = arr[idx] ?? '';
      });
      rawObjects.push(obj);
    }
  }

  const mapping: SellOutColumnMap = {
    category: guessSellOutColumn(headers, ['categoria', 'category', 'reparto', 'linea', 'specifica']),
    modelFit: guessSellOutColumn(headers, ['modello', 'model', 'style name', 'style', 'vestibilità', 'vestibilita', 'fit', 'drop']),
    color: guessSellOutColumn(headers, ['colore', 'color', 'color code', 'color name', 'variante']),
    size: guessSellOutColumn(headers, ['taglia', 'size', 'tg']),
    purchased: guessSellOutColumn(headers, ['acquistato', 'purchased', 'bought', 'ordinato', 'carico', 'qty bought', 'units']),
    sold: guessSellOutColumn(headers, ['venduto', 'sold', 'sell out', 'sell-out', 'sales', 'qty sold']),
    stock: guessSellOutColumn(headers, ['giacenza', 'stock', 'inventory', 'on hand', 'residuo', 'remaining']),
  };

  return {
    fileName: file.name,
    headers,
    rows: rawObjects,
    mapping,
  };
}
