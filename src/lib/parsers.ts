import ExcelJS from 'exceljs';
import Papa from 'papaparse';
import * as XLSX from 'xlsx';
import type {
  OrderRow,
  OrderStats,
  RefRow,
  SellOutColumnMap,
  SellOutParsedDataset,
  SourceOrderFileStat,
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

export const formatEuroExact = (v: number): string =>
  `€ ${v.toLocaleString('it-IT', {
    minimumFractionDigits: Math.abs(v - Math.round(v)) > 0.004 ? 2 : 0,
    maximumFractionDigits: 2,
  })}`;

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

function stripHeaderDecorations(h: string): string {
  return h
    .replace(/^[∑Σ•·\s]+/g, '')
    .replace(
      /(?:\s*[\(\[\-\/]?\s*(?:eur|usd|gbp|rub|chf|cad|aud|jpy|€|\$|£|₽)\s*[\)\]]?)+$/gi,
      '',
    )
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function headerMatchesCandidate(header: string, candidate: string): boolean {
  const norm = normalizeHeaderLabel(header);
  const stripped = stripHeaderDecorations(header);
  const target = candidate.toLowerCase();
  if (!norm && !stripped) return false;
  if (norm === target || stripped === target) return true;
  if (
    norm.startsWith(`${target} (`) ||
    norm.startsWith(`${target}:`) ||
    norm.startsWith(`${target} [`) ||
    norm.startsWith(`${target} -`) ||
    stripped.startsWith(`${target} (`) ||
    stripped.startsWith(`${target}:`) ||
    stripped.startsWith(`${target} [`) ||
    stripped.startsWith(`${target} -`)
  ) {
    return true;
  }
  return false;
}

function findHeaderIndex(
  headers: string[],
  candidates: string[],
  excludeIndices: number[] = [],
): number {
  const excluded = new Set(excludeIndices);
  const lowered = headers.map(normalizeHeaderLabel);
  const strippedList = headers.map(stripHeaderDecorations);
  for (const name of candidates) {
    const target = name.toLowerCase();
    const idx = lowered.findIndex((h, i) => !excluded.has(i) && h === target);
    if (idx >= 0) return idx;
  }
  for (const name of candidates) {
    const target = name.toLowerCase();
    const idx = strippedList.findIndex((h, i) => !excluded.has(i) && h === target);
    if (idx >= 0) return idx;
  }
  for (const name of candidates) {
    const idx = headers.findIndex(
      (h, i) => !excluded.has(i) && headerMatchesCandidate(h, name),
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

const sheetFormulaCache = new WeakMap<XLSX.WorkSheet, Map<string, number>>();

function evaluateSimpleFormulaExpression(
  expr: string,
  sheet: XLSX.WorkSheet,
  visited: Set<string>,
): number {
  const clean = expr.trim().replace(/^=/, '').trim();
  if (!clean) return 0;

  const evalCellAddr = (refToken: string): number => {
    const decoded = XLSX.utils.decode_cell(refToken.replace(/\$/g, '').toUpperCase());
    return evaluateSheetCellNumber(sheet, decoded.r, decoded.c, visited);
  };

  // Expand SUM(...) and ROUND(..., digits) tokens recursively inside arithmetic expressions
  const expanded = clean
    .replace(/\bSUM\s*\(([^()]+)\)/gi, (_m, argsStr: string) => {
      let total = 0;
      for (const part of argsStr.split(',')) {
        const token = part.trim();
        const rangeMatch = token.match(/^(\$?[A-Z]{1,3}\$?\d+):(\$?[A-Z]{1,3}\$?\d+)$/i);
        if (rangeMatch) {
          const s = XLSX.utils.decode_cell(rangeMatch[1].replace(/\$/g, '').toUpperCase());
          const e = XLSX.utils.decode_cell(rangeMatch[2].replace(/\$/g, '').toUpperCase());
          const rStart = Math.min(s.r, e.r);
          const rEnd = Math.max(s.r, e.r);
          const cStart = Math.min(s.c, e.c);
          const cEnd = Math.max(s.c, e.c);
          for (let rr = rStart; rr <= rEnd; rr++) {
            for (let cc = cStart; cc <= cEnd; cc++) {
              total += evaluateSheetCellNumber(sheet, rr, cc, visited);
            }
          }
        } else if (/^\$?[A-Z]{1,3}\$?\d+$/i.test(token)) {
          total += evalCellAddr(token);
        } else {
          total += evaluateSimpleFormulaExpression(token, sheet, visited);
        }
      }
      return String(total);
    })
    .replace(/\bROUND\s*\(([^(),]+),\s*(\d+)\s*\)/gi, (_m, inner: string, digitsStr: string) => {
      const val = evaluateSimpleFormulaExpression(inner, sheet, visited);
      const factor = 10 ** Math.min(6, Number(digitsStr) || 0);
      return String(Math.round(val * factor) / factor);
    });

  // Tokenize numbers, cell refs, operators + - * / ( )
  const tokens: Array<{type: 'num' | 'op' | 'paren'; val: string}> = [];
  let idx = 0;
  while (idx < expanded.length) {
    const ch = expanded[idx];
    if (/\s/.test(ch)) {
      idx++;
      continue;
    }
    if (ch === '(' || ch === ')') {
      tokens.push({type: 'paren', val: ch});
      idx++;
      continue;
    }
    if (ch === '+' || ch === '-' || ch === '*' || ch === '/') {
      tokens.push({type: 'op', val: ch});
      idx++;
      continue;
    }
    const rest = expanded.slice(idx);
    const refMatch = rest.match(/^\$?[A-Z]{1,3}\$?\d+/i);
    if (refMatch) {
      tokens.push({type: 'num', val: String(evalCellAddr(refMatch[0]))});
      idx += refMatch[0].length;
      continue;
    }
    const numMatch = rest.match(/^\d+(?:\.\d+)?/);
    if (numMatch) {
      tokens.push({type: 'num', val: numMatch[0]});
      idx += numMatch[0].length;
      continue;
    }
    return 0;
  }

  let pos = 0;
  const parseExpr = (): number => {
    let left = parseTerm();
    while (pos < tokens.length && tokens[pos].type === 'op' && (tokens[pos].val === '+' || tokens[pos].val === '-')) {
      const op = tokens[pos++].val;
      const right = parseTerm();
      left = op === '+' ? left + right : left - right;
    }
    return left;
  };
  const parseTerm = (): number => {
    let left = parseFactor();
    while (pos < tokens.length && tokens[pos].type === 'op' && (tokens[pos].val === '*' || tokens[pos].val === '/')) {
      const op = tokens[pos++].val;
      const right = parseFactor();
      left = op === '*' ? left * right : right !== 0 ? left / right : 0;
    }
    return left;
  };
  const parseFactor = (): number => {
    const tok = tokens[pos];
    if (!tok) return 0;
    if (tok.type === 'op' && (tok.val === '-' || tok.val === '+')) {
      pos++;
      const inner = parseFactor();
      return tok.val === '-' ? -inner : inner;
    }
    if (tok.type === 'paren' && tok.val === '(') {
      pos++;
      const inner = parseExpr();
      if (tokens[pos]?.val === ')') pos++;
      return inner;
    }
    if (tok.type === 'num') {
      pos++;
      const n = Number(tok.val);
      return Number.isFinite(n) ? n : 0;
    }
    return 0;
  };

  const out = parseExpr();
  return Number.isFinite(out) ? out : 0;
}

function evaluateSheetCellNumber(
  sheet: XLSX.WorkSheet,
  rowIdx: number,
  colIdx: number,
  visited: Set<string> = new Set(),
): number {
  const addr = XLSX.utils.encode_cell({r: rowIdx, c: colIdx});
  let cache = sheetFormulaCache.get(sheet);
  if (!cache) {
    cache = new Map<string, number>();
    sheetFormulaCache.set(sheet, cache);
  }
  const cached = cache.get(addr);
  if (cached !== undefined) return cached;

  const cell = sheet[addr] as XLSX.CellObject | undefined;
  if (!cell) return 0;
  if (cell.t === 'z' && typeof cell.f === 'string' && cell.f.trim() && !visited.has(addr)) {
    visited.add(addr);
    const val = evaluateSimpleFormulaExpression(cell.f, sheet, visited);
    visited.delete(addr);
    cache.set(addr, val);
    return val;
  }
  if (cell.v !== undefined && cell.v !== null && String(cell.v).trim() !== '') {
    return parseNumericValue(cell.v);
  }
  if (cell.w !== undefined && cell.w !== null && String(cell.w).trim() !== '') {
    return parseNumericValue(cell.w);
  }
  if (typeof cell.f === 'string' && cell.f.trim() && !visited.has(addr)) {
    visited.add(addr);
    const val = evaluateSimpleFormulaExpression(cell.f, sheet, visited);
    visited.delete(addr);
    cache.set(addr, val);
    return val;
  }
  return 0;
}

function readCellRaw(
  sheet: XLSX.WorkSheet,
  rowIdx: number,
  colIdx: number,
  rowArr: unknown[],
): unknown {
  if (colIdx < 0) return null;
  const addr = XLSX.utils.encode_cell({r: rowIdx, c: colIdx});
  const cell = sheet[addr] as XLSX.CellObject | undefined;
  if (cell && cell.t === 'z' && typeof cell.f === 'string' && cell.f.trim()) {
    return evaluateSheetCellNumber(sheet, rowIdx, colIdx);
  }
  const val = rowArr[colIdx];
  if (val !== null && val !== undefined && String(val).trim() !== '') {
    return val;
  }
  if (!cell) return val;
  if (cell.v !== undefined && cell.v !== null && String(cell.v).trim() !== '') {
    return cell.v;
  }
  if (cell.w !== undefined && cell.w !== null && String(cell.w).trim() !== '') {
    return cell.w;
  }
  if (typeof cell.f === 'string' && cell.f.trim()) {
    return evaluateSheetCellNumber(sheet, rowIdx, colIdx);
  }
  return val;
}

function readCellDiscountFraction(
  rawVal: unknown,
  sheet?: XLSX.WorkSheet,
  absRowIdx = -1,
  colIdx = -1,
): number {
  if (rawVal === null || rawVal === undefined) return 0;
  let isPercentFormatted = typeof rawVal === 'string' && rawVal.includes('%');
  if (!isPercentFormatted && sheet && absRowIdx >= 0 && colIdx >= 0) {
    const addr = XLSX.utils.encode_cell({r: absRowIdx, c: colIdx});
    const cell = sheet[addr] as XLSX.CellObject | undefined;
    if (
      cell &&
      ((typeof cell.w === 'string' && cell.w.includes('%')) ||
        (typeof cell.z === 'string' && cell.z.includes('%')))
    ) {
      isPercentFormatted = true;
    }
  }
  const num = Math.abs(parseNumericValue(rawVal));
  if (num <= 0) return 0;
  if (isPercentFormatted) {
    return num <= 1 && typeof rawVal === 'number' ? num : num <= 100 ? num / 100 : 0;
  }
  if (num < 1) return num;
  if (num <= 90) return num / 100;
  return 0;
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
  'style',
  'units',
  'total units',
  'qty',
  'quantity',
  'extended wholesale',
  'ext. wholesale',
  'total wholesale',
  'wholesale',
  'unit wholesale',
  'line total',
  'total',
  'color code',
  'color name',
  'modello',
  'quantità',
]);

function countOrderHeaderMatches(row: unknown[]): number {
  let matches = 0;
  for (const cell of row) {
    const raw = String(cell ?? '');
    const label = normalizeHeaderLabel(raw);
    const stripped = stripHeaderDecorations(raw);
    if (!label && !stripped) continue;
    for (const key of ORDER_HEADER_KEYS) {
      if (
        label === key ||
        stripped === key ||
        label.startsWith(`${key} (`) ||
        label.startsWith(`${key}:`) ||
        stripped.startsWith(`${key} (`) ||
        stripped.startsWith(`${key}:`)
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

export function extractRetailerFromFileName(fileName?: string): string {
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
  /^(?:customer(?:\s+(?:details?|name|code|id|number|po))?|client(?:\s+(?:details?|name|code|id))?|buyer(?:\s+(?:details?|name))?|retailer(?:\s+name)?|company(?:\s+name)?|account(?:\s+(?:name|code|id))?|cliente|nome(?:\s+cliente)?|name|ragione\s+sociale|shipping(?:\s+(?:address|info|details?|method|name))?|billing(?:\s+(?:address|info|details?|name))?|ship\s*to|bill\s*to|billing\s*&\s*shipping|shipping\s*&\s*billing|general(?:\s+info)?|summary|order\s+summary|order\s+details?|totals?|subtotal|country|ship\s*country|shipping\s*country|billing\s*country|market|paese|nazione|area|address|city|state|zip|postal(?:\s*code)?|email|e-mail|phone|tel|telephone|fax|vat|p\.?\s*iva|tax\s*id|currency|valuta|start\s*ship|complete\s*ship|linesheet|season(?:\s*year)?|event|order(?:\s*(?:id|number|#))?|po(?:\s*(?:number|#))?|notes?|comments?|style\s+(?:image|name|number|code|#)|color(?:\s+(?:code|name|#))?|units|quantity|wholesale|retail)$/i;

function isCustomerSectionHeading(label: string): boolean {
  return CUSTOMER_DETAILS_SECTION_RE.test(label);
}

function isUsableCustomerValue(raw: string): boolean {
  const s = raw.replace(/\s+/g, ' ').trim();
  if (!s || NON_CUSTOMER_VALUE_RE.test(s)) return false;
  if (KNOWN_META_FIELD_LABEL_RE.test(s.replace(/:$/, '').trim())) return false;
  return true;
}

function sanitizeCustomerCandidate(raw: string): string {
  let s = raw.replace(/\s+/g, ' ').trim();
  if (!s) return '';
  const inlineColon = s.match(/^([^:]{2,40}):\s*(.+)$/);
  if (inlineColon) {
    const lbl = normalizeHeaderLabel(inlineColon[1]);
    if (
      CUSTOMER_NAME_LABELS_TIER1.has(lbl) ||
      CUSTOMER_NAME_LABELS_SECONDARY.has(lbl) ||
      CUSTOMER_NAME_LABELS_TIER2.has(lbl)
    ) {
      s = inlineColon[2].replace(/\s+/g, ' ').trim();
    } else if (KNOWN_META_FIELD_LABEL_RE.test(lbl)) {
      return '';
    }
  }
  if (/^\d+(?:[.,]\d+)?$/.test(s)) return '';
  if (/@/.test(s)) return '';
  if (/^\+?\d[\d\s\-().]{4,}$/.test(s)) return '';
  return isUsableCustomerValue(s) ? s : '';
}

function readSheetCellText(
  sheet: XLSX.WorkSheet,
  r: number,
  c: number,
): string {
  const addr = XLSX.utils.encode_cell({r, c});
  const cell = sheet[addr] as XLSX.CellObject | undefined;
  if (!cell) return '';
  return cleanStr(cell.w ?? cell.v);
}

function readSheetCellWithMerge(
  sheet: XLSX.WorkSheet,
  r: number,
  c: number,
): {text: string; merge?: XLSX.Range} {
  let text = readSheetCellText(sheet, r, c);
  let foundMerge: XLSX.Range | undefined;
  if (Array.isArray(sheet['!merges'])) {
    for (const merge of sheet['!merges']) {
      if (r >= merge.s.r && r <= merge.e.r && c >= merge.s.c && c <= merge.e.c) {
        foundMerge = merge;
        if (!text) {
          text = readSheetCellText(sheet, merge.s.r, merge.s.c);
        }
        break;
      }
    }
  }
  return {text, merge: foundMerge};
}

function extractValueBelowCustomerDetailsInSheet(
  sheet: XLSX.WorkSheet,
  options?: {
    minRow?: number;
    maxRowExclusive?: number;
    skipRow?: number;
  },
): string {
  if (!sheet['!ref']) return '';
  const range = XLSX.utils.decode_range(sheet['!ref']);
  const minR = Math.max(range.s.r, options?.minRow ?? range.s.r);
  const maxR = Math.min(
    range.e.r,
    options?.maxRowExclusive !== undefined
      ? options.maxRowExclusive - 1
      : range.e.r,
  );
  const maxC = Math.min(range.e.c, range.s.c + 50);

  for (let r = minR; r <= maxR; r++) {
    if (options?.skipRow !== undefined && r === options.skipRow) continue;
    for (let c = range.s.c; c <= maxC; c++) {
      const {text, merge} = readSheetCellWithMerge(sheet, r, c);
      if (!text) continue;
      if (merge && (merge.s.r !== r || merge.s.c !== c)) continue;

      const normalized = normalizeHeaderLabel(text).replace(/:$/, '');
      if (!normalized || !isCustomerSectionHeading(normalized)) continue;

      const belowRow = merge ? merge.e.r + 1 : r + 1;
      if (
        options?.maxRowExclusive !== undefined &&
        belowRow >= options.maxRowExclusive
      ) {
        continue;
      }
      if (options?.skipRow !== undefined && belowRow === options.skipRow) {
        continue;
      }

      const directBelow = readSheetCellWithMerge(sheet, belowRow, c);
      const directCandidate = sanitizeCustomerCandidate(directBelow.text);
      if (directCandidate) return directCandidate;

      if (merge && merge.e.c > merge.s.c) {
        for (let cc = merge.s.c; cc <= merge.e.c; cc++) {
          if (cc === c) continue;
          const spanBelow = readSheetCellWithMerge(sheet, belowRow, cc);
          const spanCandidate = sanitizeCustomerCandidate(spanBelow.text);
          if (spanCandidate) return spanCandidate;
        }
      }
    }
  }
  return '';
}

function readWorkbookCellD8(sheet: XLSX.WorkSheet): string {
  // Excel cell D8 = 0-based row 7, col 3
  const {text} = readSheetCellWithMerge(sheet, 7, 3);
  return sanitizeCustomerCandidate(text);
}

export function extractCustomerDetailsFromRows(
  rawRows: unknown[][],
  maxScanRows = rawRows.length,
  options?: {isCustomerDetailsSheet?: boolean},
): {retailer: string; country: string} {
  let belowHeadingRetailer = '';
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
          if (!belowHeadingRetailer && r + 1 < limit) {
            const belowCandidate = sanitizeCustomerCandidate(
              cleanStr((rawRows[r + 1] ?? [])[c]),
            );
            if (belowCandidate) belowHeadingRetailer = belowCandidate;
          }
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
        if (!belowHeadingRetailer && r + 1 < limit) {
          const belowCandidate = sanitizeCustomerCandidate(
            cleanStr((rawRows[r + 1] ?? [])[c]),
          );
          if (belowCandidate) {
            belowHeadingRetailer = belowCandidate;
          }
        }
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
      const candidate = sanitizeCustomerCandidate(nonEmptyCells[0].val);
      if (candidate) {
        plainSectionRetailer = candidate;
      }
    }
  }

  return {
    retailer:
      belowHeadingRetailer ||
      tier1Retailer ||
      tier2Retailer ||
      secondaryRetailer ||
      plainSectionRetailer,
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

  // 1. Highest priority: dedicated Customer Details sheets (explicitly look below "Customer Details" cell first)
  for (const entry of rankedSheets) {
    const sheet = wb.Sheets[entry.name];
    if (!sheet) continue;
    const belowCustomer = extractValueBelowCustomerDetailsInSheet(sheet);
    if (!retailer && belowCustomer) {
      retailer = belowCustomer;
    }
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

  // 2. Scan all sheets for a "Customer Details" heading and read the cell directly below it
  if (!retailer) {
    for (const name of wb.SheetNames) {
      const sheet = wb.Sheets[name];
      if (!sheet) continue;
      const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
        header: 1,
        defval: null,
      });
      const rowOffset = sheet['!ref']
        ? XLSX.utils.decode_range(sheet['!ref']).s.r
        : 0;
      const hasOrderHeaders = rows
        .slice(0, 40)
        .some((r) => countOrderHeaderMatches(r ?? []) >= 2);
      const headerIdx = hasOrderHeaders ? findOrderHeaderRowIndex(rows) : -1;
      const absHeaderRow = headerIdx >= 0 ? headerIdx + rowOffset : undefined;

      const belowCustomer =
        absHeaderRow !== undefined
          ? extractValueBelowCustomerDetailsInSheet(sheet, {
              maxRowExclusive: absHeaderRow,
            }) ||
            extractValueBelowCustomerDetailsInSheet(sheet, {
              minRow: absHeaderRow + 1,
              skipRow: absHeaderRow,
            })
          : extractValueBelowCustomerDetailsInSheet(sheet);

      if (belowCustomer) {
        retailer = belowCustomer;
        break;
      }
    }
  }

  // 3. Fallback: check cell D8 in Customer Details sheets, then non-order sheets or above order headers (row 9+)
  if (!retailer) {
    for (const entry of rankedSheets) {
      const sheet = wb.Sheets[entry.name];
      if (!sheet) continue;
      const d8Customer = readWorkbookCellD8(sheet);
      if (d8Customer) {
        retailer = d8Customer;
        break;
      }
    }
  }

  if (!retailer) {
    for (const name of wb.SheetNames) {
      const sheet = wb.Sheets[name];
      if (!sheet) continue;
      const d8Customer = readWorkbookCellD8(sheet);
      if (!d8Customer) continue;
      const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
        header: 1,
        defval: null,
      });
      const hasOrderHeaders = rows
        .slice(0, 40)
        .some((r) => countOrderHeaderMatches(r ?? []) >= 2);
      const headerIdx = hasOrderHeaders ? findOrderHeaderRowIndex(rows) : -1;
      if (!hasOrderHeaders || headerIdx > 7) {
        retailer = d8Customer;
        break;
      }
    }
  }

  return {retailer, country};
}

function extractOrderSheetMetadata(
  rawRows: unknown[][],
  headerRowIdx: number,
  fileName?: string,
  workbookCustomerMeta?: {retailer: string; country: string},
  sheet?: XLSX.WorkSheet,
): {retailer: string; country: string} {
  const rowOffset = sheet?.['!ref']
    ? XLSX.utils.decode_range(sheet['!ref']).s.r
    : 0;
  const absHeaderRow = headerRowIdx + rowOffset;

  const belowSheetRetailer = sheet
    ? extractValueBelowCustomerDetailsInSheet(sheet, {
        maxRowExclusive: absHeaderRow,
      }) ||
      extractValueBelowCustomerDetailsInSheet(sheet, {
        minRow: absHeaderRow + 1,
        skipRow: absHeaderRow,
      })
    : '';

  const topMeta = extractCustomerDetailsFromRows(rawRows, headerRowIdx, {
    isCustomerDetailsSheet: false,
  });

  // Also scan bottom rows for a trailing "Customer details" block if top rows lacked retailer
  let bottomMeta: {retailer: string; country: string} = {retailer: '', country: ''};
  if (
    !workbookCustomerMeta?.retailer &&
    !belowSheetRetailer &&
    !topMeta.retailer &&
    rawRows.length > headerRowIdx + 1
  ) {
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

  let d8SheetRetailer = '';
  if (headerRowIdx > 7) {
    if (sheet) {
      d8SheetRetailer = readWorkbookCellD8(sheet);
    } else {
      d8SheetRetailer = sanitizeCustomerCandidate(cleanStr((rawRows[7] ?? [])[3]));
    }
  }

  let retailer =
    workbookCustomerMeta?.retailer ||
    belowSheetRetailer ||
    topMeta.retailer ||
    bottomMeta.retailer ||
    d8SheetRetailer;
  const country =
    workbookCustomerMeta?.country || topMeta.country || bottomMeta.country;

  if (!retailer) {
    retailer = extractRetailerFromFileName(fileName);
  }

  return {retailer, country};
}

const SUMMARY_ROW_RE =
  /^(?:[∑Σ]\s*)?(?:total|grand\s*total|order\s*total|final\s*total(?:\s*wholesale)?|net\s*(?:order\s*)?total(?:\s*wholesale)?|total\s*wholesale|wholesale\s*total|total\s*units?|total\s*(?:qty|quantity|pieces|pcs|amount|value|price|cost|due)|amount\s*due|sub[\s-]*total|gross\s*total|order\s*subtotal|(?:order\s+|volume\s+|line\s+|item\s+)?discount(?:\s*\([^)]*\))?|sconto(?:\s*\([^)]*\))?|totale(?:\s*(?:generale|ordine|netto|pezzi|importo|valore))?|somma)(?:\s*(?:\([A-Z€$£₽]{1,5}\)|[A-Z€$£₽]{1,5}))?(?:\s*:)?$/i;
const GRAND_TOTAL_ROW_RE =
  /^(?:[∑Σ]\s*)?(?:grand\s*total|order\s*total|final\s*total(?:\s*wholesale)?|net\s*(?:order\s*)?total(?:\s*wholesale)?|total\s*wholesale|wholesale\s*total|total\s*(?:amount|value|price|cost|due)|amount\s*due|totale\s*(?:generale|ordine|netto|importo|valore)|total|totale|somma)(?:\s*(?:\([A-Z€$£₽]{1,5}\)|[A-Z€$£₽]{1,5}))?(?:\s*:)?$/i;
const SUBTOTAL_ROW_RE =
  /^(?:sub[\s-]*total|gross\s*total|order\s*subtotal|subtotal\s*wholesale|imponibile)(?:\s*:)?$/i;
const DISCOUNT_ROW_RE =
  /^(?:(?:order\s+|volume\s+|trade\s+)?discount(?:\s*\([^)]*\))?|discount\s*%|sconto(?:\s*\([^)]*\))?)(?:\s*:)?$/i;
const HEADER_UNITS_LABEL_RE =
  /^(?:total\s*(?:units|qty|quantity|pieces|pcs)|units\s*ordered|ordered\s*units|totale\s*(?:pezzi|qta|quantita)|pezzi\s*totali)(?:\s*:)?$/i;
const HEADER_NET_TOTAL_LABEL_RE =
  /^(?:[∑Σ]\s*)?(?:order\s*total|grand\s*total|final\s*total(?:\s*wholesale)?|net\s*(?:order\s*)?total(?:\s*wholesale)?|total\s*due|amount\s*due|totale\s*(?:ordine|generale|netto))(?:\s*(?:\([A-Z€$£₽]{1,5}\)|[A-Z€$£₽]{1,5}))?(?:\s*:)?$/i;
const HEADER_GENERIC_TOTAL_LABEL_RE =
  /^(?:[∑Σ]\s*)?(?:total\s*(?:wholesale|amount|value|price|cost)|wholesale\s*total|total|totale(?:\s*(?:importo|valore))?)(?:\s*(?:\([A-Z€$£₽]{1,5}\)|[A-Z€$£₽]{1,5}))?(?:\s*:)?$/i;
const HEADER_SUBTOTAL_LABEL_RE =
  /^(?:sub[\s-]*total|gross\s*total|order\s*subtotal|gross\s*wholesale|imponibile)(?:\s*:)?$/i;

type ValueColumnTier =
  | 'net_extended'
  | 'extended'
  | 'gross_extended'
  | 'net_unit'
  | 'unit'
  | 'retail'
  | 'other_numeric';

const NET_EXTENDED_HEADERS = [
  'Final Total Wholesale',
  'Net Extended Wholesale',
  'Net Total Wholesale',
  'Net Line Total',
  'Discounted Total',
  'Net Total',
  'Final Total',
  'Final Extended Price',
  'Net Amount',
  'Total Net',
  'Totale Netto',
  'Sum Total',
];

const EXTENDED_HEADERS = [
  'Extended Wholesale',
  'Ext. Wholesale',
  'Ext Wholesale',
  'Total Wholesale',
  'Wholesale Total',
  'Extended Price',
  'Ext. Price',
  'Extended Total',
  'Ext. Total',
  'Ext Total',
  'Line Total',
  'Total Price',
  'Total Value',
  'Total Amount',
  'Total Cost',
  'Extended Cost',
  'Line Amount',
  'Total',
  'Totale',
  'Importo',
  'Valore',
  'Amount',
  'Value',
  'Subtotal',
  'Sub Total',
  'Sub-Total',
];

const GROSS_EXTENDED_HEADERS = [
  'Original Ext. Wholesale',
  'Original Extended Wholesale',
  'Orig. Ext. Wholesale',
  'Gross Extended Wholesale',
  'Gross Wholesale',
  'Original Wholesale',
];

const NET_UNIT_HEADERS = [
  'Final Unit Cost',
  'Final Unit Wholesale',
  'Net Unit Price',
  'Net Unit Wholesale',
  'Net Wholesale',
  'Discounted Wholesale',
  'Discounted Unit Price',
  'Discounted Price',
  'Net Price',
];

const UNIT_HEADERS = [
  'Unit Wholesale',
  'Wholesale Price',
  'Wholesale Cost',
  'Wholesale',
  'Unit Price',
  'Unit Cost',
  'Price',
  'Cost',
  'Prezzo',
  'Prezzo Unitario',
  'Costo',
];

const EXTENDED_RETAIL_HEADERS = [
  'Extended Retail',
  'Ext. Retail',
  'Ext Retail',
  'Total Retail',
  'Total Sugg. Retail',
  'Total Sugg Retail',
  'Total Suggested Retail',
  'Retail Total',
  'Retail Value',
  'Retail Amount',
  'Total MSRP',
  'Total RRP',
  'Total SRP',
  'Totale Retail',
  'Valore Retail',
  'Importo Retail',
];

const UNIT_RETAIL_HEADERS = [
  'Sugg. Retail',
  'Sugg Retail',
  'Sug. Retail',
  'Sug Retail',
  'Suggested Retail',
  'Suggested Retail Price',
  'Sugg. Retail Price',
  'Item Suggested Retail',
  'Unit Retail',
  'Unit Sugg. Retail',
  'Unit Suggested Retail',
  'Retail Price',
  'Retail Unit Price',
  'RT Bulk Price',
  'RT Sizes Price',
  'RT Size Price',
  'RT Price',
  'MSRP',
  'RRP',
  'SRP',
  'Unit MSRP',
  'Unit RRP',
  'Unit SRP',
  'Prezzo Retail',
  'Prezzo Retail Unitario',
  'Prezzo Consigliato',
  'Prezzo Pubblico',
  'Prezzo al Pubblico',
  'Prezzo Vendita',
  'Prezzo di Vendita',
  'Prz. Retail',
  'Prz Retail',
  'Listino',
  'PVP',
];

const RETAIL_HEADERS = [
  ...EXTENDED_RETAIL_HEADERS,
  ...UNIT_RETAIL_HEADERS,
  'Retail',
];

const RETAIL_HEADER_PATTERN_RE =
  /\b(?:msrp|rrp|srp|pvp|sugg\.?\s*retail|suggested\s*retail|rt\s*(?:bulk|sizes?|unit|total)?\s*price|prezzo\s*(?:consigliato|al\s*pubblico|pubblico|vendita|di\s*vendita|retail)|prz\.?\s*retail|valore\s*retail|totale\s*retail|importo\s*retail|listino(?:\s*(?:retail|pubblico))?|retail(?!er))\b/i;

const NON_MONEY_COLUMN_RE =
  /^(?:style\s*(?:#|number|code|name|id|tag|tags|image|minimum)?|color\s*(?:#|code|name|id|minimum)?|fab\.?\s*code|fabrication|materials|available\s*sizes|style\s*min(?:imum)?|color\s*min(?:imum)?|min(?:imum)?\s*(?:qty|units|order)?|model|modello|colore|units?|qty|quantity|pieces|pcs|quantita|quantità|qta|pezzi|size|taglia|tg|bulk|image|photo|foto|picture|retailer|customer|client|buyer|country|area|category|subcategory|specifica|silhouette|drop|fit|linea|vestibilita|vestibilità|macro\s*analisi|sottogruppo|subgroup|sku|upc|ean|barcode|gtin|date|start\s*ship|complete\s*ship|delivery|ship|season|currency|valuta|notes?|comments?|description|descrizione|line\s*#|row\s*#|id\s*joor|identifier|discount(?:\s*%)?|disc(?:\s*%)?|item\s*discount|line\s*discount|sconto)$/i;

function matchesAnyHeaderCandidate(header: string, list: string[]): boolean {
  return list.some((cand) => headerMatchesCandidate(header, cand));
}

function isWholesaleHeaderText(header: string): boolean {
  const stripped = stripHeaderDecorations(header);
  return /\b(?:wholesale|ws\s+(?:bulk|sizes?|unit)?\s*price|cost|costo)\b/i.test(stripped);
}

function classifyValueColumnTier(
  header: string,
  colIdx: number,
  excludedCols: Set<number>,
): ValueColumnTier | null {
  if (excludedCols.has(colIdx)) return null;
  const trimmed = cleanStr(header);
  if (!trimmed) return 'other_numeric';
  const stripped = stripHeaderDecorations(trimmed);
  if (NON_MONEY_COLUMN_RE.test(normalizeHeaderLabel(trimmed)) || NON_MONEY_COLUMN_RE.test(stripped)) {
    return null;
  }
  if (
    !isWholesaleHeaderText(trimmed) &&
    (matchesAnyHeaderCandidate(trimmed, RETAIL_HEADERS) || RETAIL_HEADER_PATTERN_RE.test(stripped))
  ) {
    return 'retail';
  }
  if (matchesAnyHeaderCandidate(trimmed, NET_EXTENDED_HEADERS)) return 'net_extended';
  if (matchesAnyHeaderCandidate(trimmed, EXTENDED_HEADERS)) return 'extended';
  if (matchesAnyHeaderCandidate(trimmed, GROSS_EXTENDED_HEADERS)) return 'gross_extended';
  if (matchesAnyHeaderCandidate(trimmed, NET_UNIT_HEADERS)) return 'net_unit';
  if (matchesAnyHeaderCandidate(trimmed, UNIT_HEADERS)) return 'unit';
  return 'other_numeric';
}

interface RetailColumnEntry {
  idx: number;
  kind: 'extended' | 'unit' | 'ambiguous';
  priority: number;
}

function collectRetailColumns(
  headers: string[],
  excludedCols: Set<number>,
): RetailColumnEntry[] {
  const found: RetailColumnEntry[] = [];
  for (let c = 0; c < headers.length; c++) {
    if (excludedCols.has(c)) continue;
    const raw = cleanStr(headers[c]);
    if (!raw) continue;
    const stripped = stripHeaderDecorations(raw);
    if (NON_MONEY_COLUMN_RE.test(normalizeHeaderLabel(raw)) || NON_MONEY_COLUMN_RE.test(stripped)) {
      continue;
    }
    if (isWholesaleHeaderText(raw)) continue;

    if (matchesAnyHeaderCandidate(raw, EXTENDED_RETAIL_HEADERS)) {
      found.push({idx: c, kind: 'extended', priority: 10});
      continue;
    }
    if (matchesAnyHeaderCandidate(raw, UNIT_RETAIL_HEADERS)) {
      const isSizePrice = /\brt\s*sizes?\s*price\b/i.test(stripped);
      const isBulkPrice = /\brt\s*bulk\s*price\b/i.test(stripped);
      found.push({
        idx: c,
        kind: 'unit',
        priority: isSizePrice ? 35 : isBulkPrice ? 30 : 25,
      });
      continue;
    }
    if (headerMatchesCandidate(raw, 'Retail') || RETAIL_HEADER_PATTERN_RE.test(stripped)) {
      const isExtPattern = /\b(?:total|totale|ext|extended|amount|value|valore|importo)\b/i.test(
        stripped,
      );
      const isUnitPattern =
        /\b(?:sugg\.?|suggested|unit|unitario|msrp|rrp|srp|pvp|rt\s*(?:bulk|sizes?)?\s*price|prezzo|prz\.?|listino|price)\b/i.test(
          stripped,
        );
      found.push({
        idx: c,
        kind: isExtPattern ? 'extended' : isUnitPattern ? 'unit' : 'ambiguous',
        priority: isExtPattern ? 15 : isUnitPattern ? 28 : 20,
      });
    }
  }
  return found.sort((a, b) => a.priority - b.priority || a.idx - b.idx);
}

interface DeclaredOrderSummary {
  declaredUnits: number | null;
  declaredNetTotal: number | null;
  declaredGrossTotal: number | null;
  declaredDiscountRate: number | null;
  footerUnits: number | null;
  footerByCol: Map<number, number>;
  footerLabeledNetTotal: number | null;
}

function hasCurrencyCellHint(
  raw: unknown,
  sheet?: XLSX.WorkSheet,
  rowIdx?: number,
  colIdx?: number,
): boolean {
  const s = cleanStr(raw);
  if (/(?:€|\$|£|₽|\bEUR\b|\bUSD\b|\bGBP\b|\bCHF\b|\d[.,]\d{2}(?!\d))/i.test(s)) {
    return true;
  }
  if (sheet && rowIdx !== undefined && colIdx !== undefined && colIdx >= 0) {
    const addr = XLSX.utils.encode_cell({r: rowIdx, c: colIdx});
    const cell = sheet[addr] as XLSX.CellObject | undefined;
    const z = typeof cell?.z === 'string' ? cell.z : '';
    const w = typeof cell?.w === 'string' ? cell.w : '';
    if (/(?:€|\$|£|₽|EUR|USD|GBP|CHF|\.(?:00|##)|,(?:00|##))/i.test(z)) {
      return true;
    }
    if (/(?:€|\$|£|₽|\bEUR\b|\bUSD\b|\d[.,]\d{2}(?!\d))/i.test(w)) {
      return true;
    }
  }
  return false;
}

function scanKeyValueSummaryRows(
  rows: unknown[][],
  startRow: number,
  endRowExclusive: number,
  sheet?: XLSX.WorkSheet,
  rowOffset = 0,
): {
  units: number | null;
  netTotal: number | null;
  netTotalRank: number;
  netTotalHasMoneyHint: boolean;
  subtotal: number | null;
  discountRate: number | null;
} {
  let units: number | null = null;
  let netTotal: number | null = null;
  let netTotalRank = 0;
  let netTotalHasMoneyHint = false;
  let subtotal: number | null = null;
  let discountRate: number | null = null;

  const limit = Math.min(rows.length, endRowExclusive);
  for (let rIdx = Math.max(0, startRow); rIdx < limit; rIdx++) {
    const rowArr = rows[rIdx] ?? [];
    for (let cIdx = 0; cIdx < Math.min(rowArr.length, 40); cIdx++) {
      const rawCell = sheet
        ? readCellRaw(sheet, rIdx + rowOffset, cIdx, rowArr)
        : rowArr[cIdx];
      const text = cleanStr(rawCell);
      if (!text) continue;

      const inlineMatch = text.match(/^([^:]{2,45}):\s*(.+)$/);
      if (inlineMatch) {
        const lbl = inlineMatch[1].trim();
        const rhs = inlineMatch[2].trim();
        const rhsMoney = hasCurrencyCellHint(rhs);
        if (HEADER_UNITS_LABEL_RE.test(lbl) && /\d/.test(rhs)) {
          const v = parseNumericValue(rhs);
          if (v > 0 && units === null) units = v;
          continue;
        }
        if (HEADER_NET_TOTAL_LABEL_RE.test(lbl) && /\d/.test(rhs)) {
          const v = parseNumericValue(rhs);
          if (v > 0 && (3 > netTotalRank || (3 === netTotalRank && rhsMoney && !netTotalHasMoneyHint))) {
            netTotal = v;
            netTotalRank = 3;
            netTotalHasMoneyHint = rhsMoney;
          }
          continue;
        }
        if (HEADER_GENERIC_TOTAL_LABEL_RE.test(lbl) && /\d/.test(rhs)) {
          const v = parseNumericValue(rhs);
          if (v > 0 && (2 > netTotalRank || (2 === netTotalRank && rhsMoney && !netTotalHasMoneyHint))) {
            netTotal = v;
            netTotalRank = 2;
            netTotalHasMoneyHint = rhsMoney;
          }
          continue;
        }
        if (HEADER_SUBTOTAL_LABEL_RE.test(lbl) && /\d/.test(rhs)) {
          const v = parseNumericValue(rhs);
          if (v > 0 && subtotal === null) subtotal = v;
          continue;
        }
        if (DISCOUNT_ROW_RE.test(lbl) && /\d/.test(rhs)) {
          const d = readCellDiscountFraction(rhs);
          if (d > 0 && discountRate === null) discountRate = d;
          continue;
        }
      }

      const readAdjacentRightOrBelow = (preferMoney = false): {
        raw: unknown;
        col: number;
        row: number;
        val: number;
        isMoney: boolean;
      } | null => {
        const candidates: Array<{
          raw: unknown;
          col: number;
          row: number;
          val: number;
          isMoney: boolean;
        }> = [];
        for (let offset = 1; offset <= 6 && cIdx + offset < rowArr.length; offset++) {
          const absRow = rIdx + rowOffset;
          const adjCol = cIdx + offset;
          const adj = sheet
            ? readCellRaw(sheet, absRow, adjCol, rowArr)
            : rowArr[adjCol];
          const s = cleanStr(adj);
          if (s && /\d/.test(s)) {
            const val = parseNumericValue(adj);
            if (val > 0) {
              candidates.push({
                raw: adj,
                col: adjCol,
                row: absRow,
                val,
                isMoney: hasCurrencyCellHint(adj, sheet, absRow, adjCol),
              });
            }
          }
        }
        if (candidates.length > 0) {
          if (!preferMoney || candidates.length === 1) {
            return candidates[0];
          }
          const moneyCands = candidates.filter((c) => c.isMoney);
          if (moneyCands.length > 0) {
            return moneyCands[moneyCands.length - 1];
          }
          // When a summary row lists [units, extendedMoney] side-by-side without currency formatting, take the rightmost larger value
          const nonUnits =
            units !== null
              ? candidates.filter((c) => Math.abs(c.val - units!) >= 0.001)
              : candidates;
          const pool = nonUnits.length > 0 ? nonUnits : candidates;
          return pool.reduce((best, cur) => (cur.val >= best.val ? cur : best), pool[0]);
        }
        if (rIdx + 1 < limit) {
          const nextRowArr = rows[rIdx + 1] ?? [];
          const absRow = rIdx + 1 + rowOffset;
          const below = sheet
            ? readCellRaw(sheet, absRow, cIdx, nextRowArr)
            : nextRowArr[cIdx];
          const s = cleanStr(below);
          if (s && /\d/.test(s)) {
            const val = parseNumericValue(below);
            if (val > 0) {
              return {
                raw: below,
                col: cIdx,
                row: absRow,
                val,
                isMoney: hasCurrencyCellHint(below, sheet, absRow, cIdx),
              };
            }
          }
        }
        return null;
      };

      if (HEADER_UNITS_LABEL_RE.test(text) && units === null) {
        const adj = readAdjacentRightOrBelow(false);
        if (adj && adj.val > 0) units = adj.val;
      } else if (HEADER_NET_TOTAL_LABEL_RE.test(text)) {
        const adj = readAdjacentRightOrBelow(true);
        if (adj && adj.val > 0) {
          const betterMoney = 3 === netTotalRank && adj.isMoney && !netTotalHasMoneyHint;
          if (3 > netTotalRank || betterMoney) {
            netTotal = adj.val;
            netTotalRank = 3;
            netTotalHasMoneyHint = adj.isMoney;
          }
        }
      } else if (HEADER_GENERIC_TOTAL_LABEL_RE.test(text)) {
        const adj = readAdjacentRightOrBelow(true);
        if (adj && adj.val > 0) {
          const betterMoney = 2 === netTotalRank && adj.isMoney && !netTotalHasMoneyHint;
          if (2 > netTotalRank || betterMoney) {
            netTotal = adj.val;
            netTotalRank = 2;
            netTotalHasMoneyHint = adj.isMoney;
          }
        }
      } else if (HEADER_SUBTOTAL_LABEL_RE.test(text) && subtotal === null) {
        const adj = readAdjacentRightOrBelow(true);
        if (adj && adj.val > 0) subtotal = adj.val;
      } else if (DISCOUNT_ROW_RE.test(text) && discountRate === null) {
        const pctInLabel = text.match(/(\d+(?:[.,]\d+)?)\s*%/);
        if (pctInLabel?.[1]) {
          const d = parseNumericValue(pctInLabel[1]) / 100;
          if (d > 0 && d < 0.9) discountRate = d;
        } else {
          const adj = readAdjacentRightOrBelow(false);
          if (adj) {
            const d = readCellDiscountFraction(adj.raw, sheet, adj.row, adj.col);
            if (d > 0 && d < 0.9) discountRate = d;
          }
        }
      }
    }
  }

  return {units, netTotal, netTotalRank, netTotalHasMoneyHint, subtotal, discountRate};
}

function extractWorkbookDeclaredSummary(params: {
  rawRows: unknown[][];
  headerRowIdx: number;
  footerSummaryRows: Array<{
    rowIdx: number;
    rowArr: unknown[];
    label: string;
    isGrandTotal: boolean;
    isSubtotal: boolean;
    isDiscount: boolean;
  }>;
  colUnits: number;
  colBulk: number;
  sizeCols: Array<{idx: number; label: string}>;
  colTiers: Map<number, ValueColumnTier>;
  sheet?: XLSX.WorkSheet;
  rowOffset: number;
  workbook?: XLSX.WorkBook;
  primarySheetName?: string;
}): DeclaredOrderSummary {
  const {
    rawRows,
    headerRowIdx,
    footerSummaryRows,
    colUnits,
    colBulk,
    sizeCols,
    colTiers,
    sheet,
    rowOffset,
    workbook,
    primarySheetName,
  } = params;

  const readVal = (rIdx: number, cIdx: number, rowArr: unknown[]): unknown =>
    sheet ? readCellRaw(sheet, rIdx + rowOffset, cIdx, rowArr) : rowArr[cIdx];

  const sizeColIdxSet = new Set(sizeCols.map((s) => s.idx));
  let footerUnits: number | null = null;
  const footerByCol = new Map<number, number>();
  let footerLabeledNetTotal: number | null = null;
  let footerLabeledNetTotalRank = 0;
  let footerLabeledMoneyHint = false;
  let footerSubtotal: number | null = null;
  let footerDiscountRate: number | null = null;

  for (const fr of footerSummaryRows) {
    const r = fr.rowArr;
    if (fr.isDiscount) {
      const pctInLabel = fr.label.match(/(\d+(?:[.,]\d+)?)\s*%/);
      if (pctInLabel?.[1]) {
        const d = parseNumericValue(pctInLabel[1]) / 100;
        if (d > 0 && d < 0.9) footerDiscountRate = d;
      }
      if (footerDiscountRate === null) {
        for (let c = 0; c < r.length; c++) {
          const cellRaw = readVal(fr.rowIdx, c, r);
          const s = cleanStr(cellRaw);
          if (!s || !/\d/.test(s)) continue;
          const d = readCellDiscountFraction(cellRaw, sheet, fr.rowIdx + rowOffset, c);
          if (d > 0 && d < 0.9 && (s.includes('%') || Math.abs(parseNumericValue(cellRaw)) < 1)) {
            footerDiscountRate = d;
            break;
          }
        }
      }
      continue;
    }

    if (fr.isSubtotal) {
      for (const [cIdx, tier] of colTiers.entries()) {
        if (tier === 'retail' || tier === 'unit' || tier === 'net_unit') continue;
        const v = parseNumericValue(readVal(fr.rowIdx, cIdx, r));
        if (v > 0) {
          footerSubtotal = v;
          break;
        }
      }
      if (footerSubtotal === null) {
        for (let c = r.length - 1; c >= 0; c--) {
          if (c === colUnits || c === colBulk || sizeColIdxSet.has(c)) continue;
          const s = cleanStr(readVal(fr.rowIdx, c, r));
          if (s && /\d/.test(s) && !SUBTOTAL_ROW_RE.test(s)) {
            const v = parseNumericValue(s);
            if (v > 0) {
              footerSubtotal = v;
              break;
            }
          }
        }
      }
      continue;
    }

    if (fr.isGrandTotal) {
      let totSizeSum = 0;
      for (const sc of sizeCols) {
        const q = parseNumericValue(readVal(fr.rowIdx, sc.idx, r));
        if (q > 0) totSizeSum += q;
      }
      const totBulk = colBulk >= 0 ? Math.max(0, parseNumericValue(readVal(fr.rowIdx, colBulk, r))) : 0;
      const totRawUnits = colUnits >= 0 ? parseNumericValue(readVal(fr.rowIdx, colUnits, r)) : 0;
      const totUnits = totRawUnits > 0 ? totRawUnits : totSizeSum + totBulk;
      if (totUnits > 0) footerUnits = totUnits;

      const rowColVals = new Map<number, number>();
      for (const [cIdx] of colTiers.entries()) {
        const v = parseNumericValue(readVal(fr.rowIdx, cIdx, r));
        if (v > 0) {
          rowColVals.set(cIdx, v);
        }
      }
      if (rowColVals.size > 0) {
        for (const [cIdx, v] of rowColVals.entries()) {
          footerByCol.set(cIdx, v);
        }
      }

      // Check key-value total cells on this footer row (skip size/unit/bulk columns and prefer money-formatted or extended columns)
      for (let c = 0; c < r.length; c++) {
        const cellTxt = cleanStr(readVal(fr.rowIdx, c, r));
        if (!cellTxt) continue;
        const isExplicitNetOrderLabel = HEADER_NET_TOTAL_LABEL_RE.test(cellTxt);
        if (isExplicitNetOrderLabel || GRAND_TOTAL_ROW_RE.test(cellTxt)) {
          const footerCands: Array<{v: number; isMoney: boolean; isExtCol: boolean}> = [];
          for (let off = 1; off <= 6 && c + off < r.length; off++) {
            const adjCol = c + off;
            if (adjCol === colUnits || adjCol === colBulk || sizeColIdxSet.has(adjCol)) continue;
            const adjTier = colTiers.get(adjCol);
            if (
              !isExplicitNetOrderLabel &&
              (adjTier === 'unit' || adjTier === 'net_unit' || adjTier === 'retail')
            ) {
              continue;
            }
            const adjRaw = readVal(fr.rowIdx, adjCol, r);
            const adjStr = cleanStr(adjRaw);
            if (adjStr && /\d/.test(adjStr)) {
              const v = parseNumericValue(adjRaw);
              if (v > 0) {
                footerCands.push({
                  v,
                  isMoney: hasCurrencyCellHint(adjRaw, sheet, fr.rowIdx + rowOffset, adjCol),
                  isExtCol:
                    adjTier === 'net_extended' ||
                    adjTier === 'extended' ||
                    adjTier === 'gross_extended',
                });
              }
            }
          }
          if (footerCands.length > 0) {
            const best =
              footerCands.find((fc) => fc.isExtCol && fc.isMoney) ??
              footerCands.find((fc) => fc.isExtCol) ??
              footerCands.find((fc) => fc.isMoney) ??
              footerCands[footerCands.length - 1];
            const rank = isExplicitNetOrderLabel ? 3 : 2;
            const betterHint =
              rank === footerLabeledNetTotalRank && best.isMoney && !footerLabeledMoneyHint;
            if (rank > footerLabeledNetTotalRank || betterHint) {
              footerLabeledNetTotal = best.v;
              footerLabeledNetTotalRank = rank;
              footerLabeledMoneyHint = best.isMoney;
            }
          }
        }
      }
    }
  }

  // Scan header block above table in primary sheet
  const headerScan = scanKeyValueSummaryRows(rawRows, 0, headerRowIdx, sheet, rowOffset);

  // Scan all other sheets in workbook (e.g. Summary / Order Details) if present
  let otherUnits: number | null = null;
  let otherNetTotal: number | null = null;
  let otherNetTotalRank = 0;
  let otherNetTotalMoneyHint = false;
  let otherSubtotal: number | null = null;
  let otherDiscountRate: number | null = null;

  if (workbook && workbook.SheetNames.length > 1) {
    for (const sName of workbook.SheetNames) {
      if (primarySheetName && sName === primarySheetName) continue;
      const ws = workbook.Sheets[sName];
      if (!ws) continue;
      const sOffset = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']).s.r : 0;
      const sRows = XLSX.utils.sheet_to_json<unknown[]>(ws, {
        header: 1,
        defval: null,
      });
      const hasTableHeader = sRows
        .slice(0, 40)
        .some((row) => countOrderHeaderMatches(row ?? []) >= 2);
      const scanLimit = hasTableHeader
        ? findOrderHeaderRowIndex(sRows)
        : Math.min(sRows.length, 150);
      const scanned = scanKeyValueSummaryRows(sRows, 0, scanLimit, ws, sOffset);
      if (otherUnits === null && scanned.units !== null) otherUnits = scanned.units;
      if (
        scanned.netTotal !== null &&
        (scanned.netTotalRank > otherNetTotalRank ||
          (scanned.netTotalRank === otherNetTotalRank &&
            scanned.netTotalHasMoneyHint &&
            !otherNetTotalMoneyHint))
      ) {
        otherNetTotal = scanned.netTotal;
        otherNetTotalRank = scanned.netTotalRank;
        otherNetTotalMoneyHint = scanned.netTotalHasMoneyHint;
      }
      if (otherSubtotal === null && scanned.subtotal !== null) otherSubtotal = scanned.subtotal;
      if (otherDiscountRate === null && scanned.discountRate !== null) {
        otherDiscountRate = scanned.discountRate;
      }
    }
  }

  // Pick best footer value by column tier priority (never let unit column override extended column!)
  let footerBestColValue: number | null = null;
  const tierPriority: ValueColumnTier[] = [
    'net_extended',
    'extended',
    'gross_extended',
    'other_numeric',
    'net_unit',
    'unit',
  ];
  for (const tierTarget of tierPriority) {
    for (const [cIdx, val] of footerByCol.entries()) {
      if (colTiers.get(cIdx) === tierTarget && val > 0) {
        footerBestColValue = val;
        break;
      }
    }
    if (footerBestColValue !== null) break;
  }

  // Check if footerBestColValue ONLY came from a 'unit' or 'net_unit' column while a true header/summary net total exists
  const footerBestColIdx = [...footerByCol.entries()].find(
    ([, val]) => val === footerBestColValue,
  )?.[0];
  const footerBestTier =
    footerBestColIdx !== undefined ? colTiers.get(footerBestColIdx) : undefined;
  const footerCameOnlyFromUnitCol =
    footerBestTier === 'unit' || footerBestTier === 'net_unit';
  const footerMoneyFallback = !footerCameOnlyFromUnitCol ? footerBestColValue : null;

  const declaredUnits = footerUnits ?? headerScan.units ?? otherUnits ?? null;
  const isLikelyUnitCountCollision = (
    val: number | null,
    hasMoneyHint: boolean,
  ): boolean => {
    if (val === null || declaredUnits === null || declaredUnits <= 0) return false;
    if (Math.abs(val - declaredUnits) >= 0.001) return false;
    if (hasMoneyHint) return false;
    if (footerMoneyFallback !== null && footerMoneyFallback > declaredUnits * 1.5) {
      return true;
    }
    return false;
  };

  let declaredNetTotal: number | null = null;
  if (
    headerScan.netTotal !== null &&
    headerScan.netTotalRank >= 3 &&
    !isLikelyUnitCountCollision(headerScan.netTotal, headerScan.netTotalHasMoneyHint)
  ) {
    declaredNetTotal = headerScan.netTotal;
  } else if (
    otherNetTotal !== null &&
    otherNetTotalRank >= 3 &&
    !isLikelyUnitCountCollision(otherNetTotal, otherNetTotalMoneyHint)
  ) {
    declaredNetTotal = otherNetTotal;
  } else if (
    footerLabeledNetTotal !== null &&
    footerLabeledNetTotalRank >= 3 &&
    !isLikelyUnitCountCollision(footerLabeledNetTotal, footerLabeledMoneyHint)
  ) {
    declaredNetTotal = footerLabeledNetTotal;
  } else if (
    footerMoneyFallback !== null ||
    (footerLabeledNetTotal !== null &&
      !isLikelyUnitCountCollision(footerLabeledNetTotal, footerLabeledMoneyHint))
  ) {
    const cleanFooterLabeled =
      footerLabeledNetTotal !== null &&
      !isLikelyUnitCountCollision(footerLabeledNetTotal, footerLabeledMoneyHint)
        ? footerLabeledNetTotal
        : null;
    declaredNetTotal =
      cleanFooterLabeled !== null &&
      footerDiscountRate !== null &&
      footerMoneyFallback !== null &&
      cleanFooterLabeled < footerMoneyFallback
        ? cleanFooterLabeled
        : (footerMoneyFallback ?? cleanFooterLabeled);
  } else if (
    headerScan.netTotal !== null &&
    !isLikelyUnitCountCollision(headerScan.netTotal, headerScan.netTotalHasMoneyHint)
  ) {
    declaredNetTotal = headerScan.netTotal;
  } else if (
    otherNetTotal !== null &&
    !isLikelyUnitCountCollision(otherNetTotal, otherNetTotalMoneyHint)
  ) {
    declaredNetTotal = otherNetTotal;
  } else if (
    footerLabeledNetTotal !== null &&
    !isLikelyUnitCountCollision(footerLabeledNetTotal, footerLabeledMoneyHint)
  ) {
    declaredNetTotal = footerLabeledNetTotal;
  } else if (footerMoneyFallback !== null) {
    declaredNetTotal = footerMoneyFallback;
  }

  const declaredGrossTotal = footerSubtotal ?? headerScan.subtotal ?? otherSubtotal ?? null;
  const declaredDiscountRate =
    footerDiscountRate ?? headerScan.discountRate ?? otherDiscountRate ?? null;

  return {
    declaredUnits,
    declaredNetTotal,
    declaredGrossTotal,
    declaredDiscountRate,
    footerUnits,
    footerByCol,
    footerLabeledNetTotal,
  };
}

interface ParsedItemCandidateRow {
  rowIdx: number;
  rowArr: unknown[];
  units: number;
  sizeUnits?: Record<string, number>;
  rawStyleName: string;
  rawStyleCell: string;
  rawColorName: string;
  rawColorCode: string;
  origColVal: number;
  discountFrac: number;
}

interface ValueStrategy {
  id: string;
  label: string;
  tier: ValueColumnTier | 'computed_net_unit' | 'computed_unit' | 'reconciled';
  colIdx: number | null;
  isUnitMultiplied: boolean;
  isRetail: boolean;
  isUnitDirectFallback: boolean;
  values: number[];
  origValues: number[];
  sum: number;
}

function verifyAndSelectOrderValues(params: {
  itemRows: ParsedItemCandidateRow[];
  headers: string[];
  colTiers: Map<number, ValueColumnTier>;
  colOrigValue: number;
  colDiscount: number;
  declared: DeclaredOrderSummary;
  sheet?: XLSX.WorkSheet;
  rowOffset: number;
}): {
  chosenValues: number[];
  chosenOrigValues: number[];
  valueSource: string;
  verificationAttempts: number;
  resolvedDeclaredValue: number | null;
} {
  const {
    itemRows,
    headers,
    colTiers,
    colOrigValue,
    colDiscount,
    declared,
    sheet,
    rowOffset,
  } = params;

  const readNum = (row: ParsedItemCandidateRow, cIdx: number): number => {
    if (cIdx < 0) return 0;
    const raw = sheet
      ? readCellRaw(sheet, row.rowIdx + rowOffset, cIdx, row.rowArr)
      : row.rowArr[cIdx];
    return parseNumericValue(raw);
  };

  const strategies: ValueStrategy[] = [];
  const hasLineDiscount = colDiscount >= 0 && itemRows.some((r) => r.discountFrac > 0);
  const unitCols: Array<{cIdx: number; tier: 'net_unit' | 'unit'}> = [];

  for (const [cIdx, tier] of colTiers.entries()) {
    if (tier === 'net_unit' || tier === 'unit') {
      unitCols.push({cIdx, tier});
    }
  }

  const computeRowFallback = (row: ParsedItemCandidateRow, discountScale = 1): number => {
    if (row.origColVal > 0 && discountScale === 1) return row.origColVal;
    for (const u of unitCols) {
      if (u.tier === 'net_unit') {
        const p = readNum(row, u.cIdx);
        if (p > 0 && row.units > 0) return p * row.units;
      }
    }
    for (const u of unitCols) {
      if (u.tier === 'unit') {
        const p = readNum(row, u.cIdx);
        if (p > 0 && row.units > 0) {
          const lineDisc = row.discountFrac > 0 ? 1 - row.discountFrac : 1;
          return p * row.units * lineDisc * discountScale;
        }
      }
    }
    return 0;
  };

  // 1. Direct extended columns (net_extended, extended, gross_extended, other_numeric)
  for (const [cIdx, tier] of colTiers.entries()) {
    if (tier === 'retail' || tier === 'unit' || tier === 'net_unit') continue;
    const colLabel = cleanStr(headers[cIdx]) || `Col ${cIdx + 1}`;
    const rawColNums = itemRows.map((row) => readNum(row, cIdx));
    if (rawColNums.every((v) => v <= 0)) continue;

    // Fill rare empty cells on positive-unit rows using fallback
    const filled = rawColNums.map((v, idx) =>
      v > 0 ? v : itemRows[idx].units > 0 ? computeRowFallback(itemRows[idx]) : 0,
    );
    const origs = itemRows.map((row, idx) =>
      row.origColVal > 0 ? row.origColVal : filled[idx],
    );
    strategies.push({
      id: `col:${cIdx}`,
      label: colLabel,
      tier,
      colIdx: cIdx,
      isUnitMultiplied: false,
      isRetail: false,
      isUnitDirectFallback: false,
      values: filled,
      origValues: origs,
      sum: filled.reduce((a, b) => a + b, 0),
    });

    if (hasLineDiscount && tier !== 'net_extended') {
      const discVals = filled.map((v, idx) =>
        itemRows[idx].discountFrac > 0 ? v * (1 - itemRows[idx].discountFrac) : v,
      );
      strategies.push({
        id: `col_line_disc:${cIdx}`,
        label: `${colLabel} (-sconto riga)`,
        tier: 'net_extended',
        colIdx: cIdx,
        isUnitMultiplied: false,
        isRetail: false,
        isUnitDirectFallback: false,
        values: discVals,
        origValues: filled,
        sum: discVals.reduce((a, b) => a + b, 0),
      });
    }
  }

  // 2. Unit Price * Units (for net_unit and unit columns)
  for (const {cIdx, tier} of unitCols) {
    const colLabel = cleanStr(headers[cIdx]) || `Col ${cIdx + 1}`;
    const unitNums = itemRows.map((row) => readNum(row, cIdx));
    if (unitNums.every((v) => v <= 0)) continue;

    const multiplied = unitNums.map((p, idx) => p * itemRows[idx].units);
    const origs = itemRows.map((row, idx) =>
      row.origColVal > 0 ? row.origColVal : multiplied[idx],
    );

    strategies.push({
      id: `mul:${cIdx}`,
      label: `Units × ${colLabel}`,
      tier: tier === 'net_unit' ? 'computed_net_unit' : 'computed_unit',
      colIdx: cIdx,
      isUnitMultiplied: true,
      isRetail: false,
      isUnitDirectFallback: false,
      values: multiplied,
      origValues: origs,
      sum: multiplied.reduce((a, b) => a + b, 0),
    });

    if (hasLineDiscount && tier === 'unit') {
      const mulDisc = multiplied.map((v, idx) =>
        itemRows[idx].discountFrac > 0 ? v * (1 - itemRows[idx].discountFrac) : v,
      );
      strategies.push({
        id: `mul_line_disc:${cIdx}`,
        label: `Units × ${colLabel} (-sconto riga)`,
        tier: 'computed_net_unit',
        colIdx: cIdx,
        isUnitMultiplied: true,
        isRetail: false,
        isUnitDirectFallback: false,
        values: mulDisc,
        origValues: multiplied,
        sum: mulDisc.reduce((a, b) => a + b, 0),
      });
    }

    // Also retain unmultiplied unit col ONLY as a lowest-rank fallback if declared total proves it's actually extended
    strategies.push({
      id: `unit_direct:${cIdx}`,
      label: `${colLabel} (diretto)`,
      tier,
      colIdx: cIdx,
      isUnitMultiplied: false,
      isRetail: false,
      isUnitDirectFallback: true,
      values: unitNums,
      origValues: origs,
      sum: unitNums.reduce((a, b) => a + b, 0),
    });
  }

  // 3. Original extended column if not yet included
  if (colOrigValue >= 0 && !strategies.some((s) => s.colIdx === colOrigValue && !s.isUnitMultiplied)) {
    const colLabel = cleanStr(headers[colOrigValue]) || `Col ${colOrigValue + 1}`;
    const vals = itemRows.map((row) => row.origColVal);
    if (vals.some((v) => v > 0)) {
      strategies.push({
        id: `orig:${colOrigValue}`,
        label: colLabel,
        tier: 'gross_extended',
        colIdx: colOrigValue,
        isUnitMultiplied: false,
        isRetail: false,
        isUnitDirectFallback: false,
        values: vals,
        origValues: vals,
        sum: vals.reduce((a, b) => a + b, 0),
      });
    }
  }

  // 4. Document-level Discount / Declared Net Total reconciliation strategies
  const baseStrategies = [...strategies];
  if (declared.declaredDiscountRate !== null && declared.declaredDiscountRate > 0 && declared.declaredDiscountRate < 0.85) {
    const factor = 1 - declared.declaredDiscountRate;
    for (const s of baseStrategies) {
      if (s.isRetail || s.isUnitDirectFallback || s.tier === 'net_extended' || s.tier === 'computed_net_unit') {
        continue;
      }
      const discounted = s.values.map((v) => v * factor);
      strategies.push({
        id: `doc_disc:${s.id}`,
        label: `${s.label} (-${(declared.declaredDiscountRate * 100).toFixed(0)}%)`,
        tier: 'reconciled',
        colIdx: s.colIdx,
        isUnitMultiplied: s.isUnitMultiplied,
        isRetail: false,
        isUnitDirectFallback: false,
        values: discounted,
        origValues: s.values,
        sum: discounted.reduce((a, b) => a + b, 0),
      });
    }
  }

  if (declared.declaredNetTotal !== null && declared.declaredNetTotal > 0) {
    const targetNet = declared.declaredNetTotal;
    for (const s of baseStrategies) {
      if (s.isRetail || s.isUnitDirectFallback || s.sum <= targetNet + 0.05) continue;
      const impliedFactor = targetNet / s.sum;
      const matchesGrossSubtotal =
        declared.declaredGrossTotal !== null &&
        Math.abs(s.sum - declared.declaredGrossTotal) <= Math.max(0.5, declared.declaredGrossTotal * 0.005);
      const matchesFooterSubtotal =
        s.colIdx !== null &&
        declared.footerByCol.get(s.colIdx) !== undefined &&
        Math.abs(s.sum - (declared.footerByCol.get(s.colIdx) ?? 0)) < 0.05;
      const cleanOrderDiscount =
        impliedFactor >= 0.4 &&
        impliedFactor <= 0.995 &&
        (s.isUnitMultiplied || matchesGrossSubtotal || matchesFooterSubtotal);
      if (matchesGrossSubtotal || cleanOrderDiscount) {
        const pctLabel = Math.round((1 - impliedFactor) * 100);
        const reconciled = s.values.map((v) => v * impliedFactor);
        strategies.push({
          id: `reconcile_net:${s.id}`,
          label: `${s.label} (-${pctLabel}% ordine)`,
          tier: 'reconciled',
          colIdx: s.colIdx,
          isUnitMultiplied: s.isUnitMultiplied,
          isRetail: false,
          isUnitDirectFallback: false,
          values: reconciled,
          origValues: s.values,
          sum: reconciled.reduce((a, b) => a + b, 0),
        });
      }
    }
  }

  // 5. Retail columns ONLY as absolute last resort when no non-retail strategies exist
  if (!strategies.some((s) => !s.isRetail && s.sum > 0)) {
    for (const [cIdx, tier] of colTiers.entries()) {
      if (tier !== 'retail') continue;
      const colLabel = cleanStr(headers[cIdx]) || `Col ${cIdx + 1}`;
      const rawVals = itemRows.map((row) => readNum(row, cIdx));
      if (rawVals.some((v) => v > 0)) {
        strategies.push({
          id: `retail:${cIdx}`,
          label: colLabel,
          tier: 'retail',
          colIdx: cIdx,
          isUnitMultiplied: false,
          isRetail: true,
          isUnitDirectFallback: false,
          values: rawVals,
          origValues: rawVals,
          sum: rawVals.reduce((a, b) => a + b, 0),
        });
      }
    }
  }

  // Determine authoritative targetDeclaredValue: ignore a unit-column footer sum or unit-count collision if ANY extended/computed strategy disagrees with it!
  const itemTotalUnits = itemRows.reduce((s, r) => s + r.units, 0);
  const effectiveDeclaredUnits =
    declared.declaredUnits !== null && declared.declaredUnits > 0
      ? declared.declaredUnits
      : itemTotalUnits;
  let targetDeclaredValue = declared.declaredNetTotal;
  if (
    targetDeclaredValue !== null &&
    effectiveDeclaredUnits > 0 &&
    Math.abs(targetDeclaredValue - effectiveDeclaredUnits) < 0.001 &&
    strategies.some(
      (s) =>
        !s.isRetail &&
        !s.isUnitDirectFallback &&
        s.sum > effectiveDeclaredUnits * 1.5,
    ) &&
    !strategies.some(
      (s) =>
        !s.isRetail &&
        !s.isUnitDirectFallback &&
        Math.abs(s.sum - targetDeclaredValue!) < 0.05,
    )
  ) {
    targetDeclaredValue = null;
  }
  if (
    targetDeclaredValue === null &&
    declared.footerByCol.size > 0
  ) {
    const hasMoneyStrategyAboveUnits =
      effectiveDeclaredUnits > 0 &&
      strategies.some(
        (s) =>
          !s.isRetail &&
          !s.isUnitDirectFallback &&
          s.sum > effectiveDeclaredUnits * 1.5,
      );
    const firstFooterEntry = [...declared.footerByCol.entries()].find(([cIdx, val]) => {
      const tier = colTiers.get(cIdx);
      if (tier === 'unit' || tier === 'net_unit' || tier === 'retail') return false;
      if (
        hasMoneyStrategyAboveUnits &&
        effectiveDeclaredUnits > 0 &&
        Math.abs(val - effectiveDeclaredUnits) < 0.001
      ) {
        return false;
      }
      return true;
    });
    if (firstFooterEntry) {
      targetDeclaredValue = firstFooterEntry[1];
    }
  }
  if (
    targetDeclaredValue !== null &&
    effectiveDeclaredUnits > 0 &&
    Math.abs(targetDeclaredValue - effectiveDeclaredUnits) < 0.001 &&
    strategies.some(
      (s) =>
        !s.isRetail &&
        !s.isUnitDirectFallback &&
        s.sum > effectiveDeclaredUnits * 1.5,
    ) &&
    !strategies.some(
      (s) =>
        !s.isRetail &&
        !s.isUnitDirectFallback &&
        Math.abs(s.sum - targetDeclaredValue!) < 0.05,
    )
  ) {
    targetDeclaredValue = null;
  }

  // Unit-price trap detector: returns true when an unmultiplied strategy holds per-unit values instead of extended line totals
  const multiUnitIndices = itemRows
    .map((r, idx) => (r.units >= 2 ? idx : -1))
    .filter((idx) => idx >= 0);

  const checkBehavesLikeUnitPrice = (s: ValueStrategy): boolean => {
    if (s.isUnitMultiplied || s.isRetail || s.values.length === 0) return false;
    if (s.isUnitDirectFallback) return true;
    if (multiUnitIndices.length === 0) return false;

    // Compare against explicit unit columns
    for (const {cIdx} of unitCols) {
      if (s.colIdx === cIdx) return true;
      let matchCount = 0;
      for (const idx of multiUnitIndices) {
        const uVal = readNum(itemRows[idx], cIdx);
        const sVal = s.values[idx];
        if (uVal > 0 && Math.abs(sVal - uVal) <= Math.max(0.05, uVal * 0.015)) {
          matchCount++;
        }
      }
      if (matchCount / multiUnitIndices.length >= 0.6) return true;
    }

    // Compare against any other non-retail column whose values equal s.values * units
    for (const other of strategies) {
      if (other === s || other.isRetail || other.colIdx === s.colIdx) continue;
      let extMatch = 0;
      for (const idx of multiUnitIndices) {
        const expectedExt = s.values[idx] * itemRows[idx].units;
        const oVal = other.values[idx];
        if (
          expectedExt > s.values[idx] * 1.1 &&
          Math.abs(oVal - expectedExt) <= Math.max(0.15, expectedExt * 0.12)
        ) {
          extMatch++;
        }
      }
      if (extMatch / multiUnitIndices.length >= 0.6) return true;
    }

    return false;
  };

  const tierScoreMap: Record<ValueStrategy['tier'], number> = {
    net_extended: 120,
    extended: 100,
    computed_net_unit: 90,
    computed_unit: 78,
    gross_extended: 60,
    reconciled: 55,
    other_numeric: 20,
    net_unit: -250,
    unit: -300,
    retail: -800,
  };

  const scoreStrategy = (s: ValueStrategy): number => {
    if (s.sum <= 0) return -9999;
    let score = tierScoreMap[s.tier] ?? 0;
    const isUnitTrap = checkBehavesLikeUnitPrice(s);

    if (targetDeclaredValue !== null && targetDeclaredValue > 0) {
      const diff = Math.abs(s.sum - targetDeclaredValue);
      if (diff < 0.05) {
        score += 2000;
      } else if (diff < Math.max(1.0, targetDeclaredValue * 0.005)) {
        score += 1200;
      } else if (diff < Math.max(5.0, targetDeclaredValue * 0.02)) {
        score += 400;
      }
    }

    // Bonus when row values agree with units * unitPrice (within +/-15% to allow discounts)
    if (unitCols.length > 0 && !s.isUnitDirectFallback) {
      let physicsOk = 0;
      let checked = 0;
      for (const idx of multiUnitIndices) {
        const row = itemRows[idx];
        let refUnit = 0;
        for (const u of unitCols) {
          const p = readNum(row, u.cIdx);
          if (p > 0) {
            refUnit = p;
            break;
          }
        }
        if (refUnit > 0) {
          checked++;
          const expected = refUnit * row.units;
          if (Math.abs(s.values[idx] - expected) <= Math.max(0.25, expected * 0.25)) {
            physicsOk++;
          }
        }
      }
      if (checked > 0 && physicsOk / checked >= 0.6) {
        score += 220;
      }
    }

    if (isUnitTrap) {
      const matchesDeclaredExactly =
        targetDeclaredValue !== null &&
        Math.abs(s.sum - targetDeclaredValue) < 0.05;
      if (!matchesDeclaredExactly) {
        score -= 650;
      }
    }

    // Slight preference for native columns over reconstructed formulas when totals tie
    if (s.tier === 'reconciled') {
      score -= 2;
    }

    return score;
  };

  // Iterative Verification Loop: score, rank, and verify top candidates until parity & physics pass
  const ranked = [...strategies].sort((a, b) => scoreStrategy(b) - scoreStrategy(a));
  let attempts = 0;
  let winner: ValueStrategy | null = null;

  for (const cand of ranked) {
    attempts++;
    const isUnitTrap = checkBehavesLikeUnitPrice(cand);
    const declaredOk =
      targetDeclaredValue === null ||
      Math.abs(cand.sum - targetDeclaredValue) < 0.05;

    if (!isUnitTrap && declaredOk) {
      winner = cand;
      break;
    }
    if (!winner) {
      winner = cand;
    } else {
      const winnerTrap = checkBehavesLikeUnitPrice(winner);
      const winnerDeclaredOk =
        targetDeclaredValue === null ||
        Math.abs(winner.sum - targetDeclaredValue) < 0.05;
      if ((winnerTrap && !isUnitTrap) || (!winnerDeclaredOk && declaredOk)) {
        winner = cand;
      }
    }
  }

  // Fallback if all unit columns matched unit-price footer when a computed strategy didn't match a declared value
  if (
    targetDeclaredValue === null &&
    winner &&
    winner.isUnitDirectFallback &&
    strategies.some((s) => s.isUnitMultiplied && s.sum > 0)
  ) {
    const computedWinner = strategies.find((s) => s.isUnitMultiplied && s.sum > 0);
    if (computedWinner) {
      winner = computedWinner;
      attempts++;
    }
  }

  if (!winner) {
    return {
      chosenValues: itemRows.map((r) => r.origColVal),
      chosenOrigValues: itemRows.map((r) => r.origColVal),
      valueSource: 'Nessuna colonna importo',
      verificationAttempts: attempts,
      resolvedDeclaredValue: targetDeclaredValue,
    };
  }

  return {
    chosenValues: winner.values,
    chosenOrigValues: winner.origValues,
    valueSource: winner.label,
    verificationAttempts: attempts,
    resolvedDeclaredValue: targetDeclaredValue,
  };
}

function parseOrderMatrix(
  rawRows: unknown[][],
  sheet?: XLSX.WorkSheet,
  embeddedByRow?: Map<number, string>,
  rowOffset = 0,
  options?: {
    fileName?: string;
    workbookCustomerMeta?: {retailer: string; country: string};
    workbook?: XLSX.WorkBook;
    sheetName?: string;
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
    sheet,
  );

  const readCell = (rowIdx: number, colIdx: number, rowArr: unknown[]): unknown =>
    sheet
      ? readCellRaw(sheet, rowIdx + rowOffset, colIdx, rowArr)
      : colIdx >= 0
        ? rowArr[colIdx]
        : null;

  const valueColIdx = findHeaderIndex(headers, [
    ...NET_EXTENDED_HEADERS,
    ...EXTENDED_HEADERS,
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
    origValue: findHeaderIndex(headers, GROSS_EXTENDED_HEADERS),
    unitPrice: findHeaderIndex(
      headers,
      [...NET_UNIT_HEADERS, ...UNIT_HEADERS],
      valueColIdx >= 0 ? [valueColIdx] : [],
    ),
    discount: findHeaderIndex(headers, [
      'Discount',
      'Item Discount',
      'Line Discount',
      'Discount %',
      'Disc %',
      'Disc',
      'Sconto',
    ]),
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
    retailPrice: findHeaderIndex(headers, RETAIL_HEADERS),
    season: findHeaderIndex(headers, ['Season', 'Stagione', 'Collection', 'Collezione']),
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

  const excludedCols = new Set<number>();
  [
    col.image,
    col.styleName,
    col.styleNumber,
    col.colorName,
    col.colorCode,
    col.units,
    col.discount,
    col.retailer,
    col.category,
    col.subcategory,
    col.country,
    col.styleTag,
    col.drop,
    col.macroAnalisi,
    col.sottogruppo,
    col.size,
    col.bulk,
    ...sizeCols.map((s) => s.idx),
  ].forEach((idx) => {
    if (idx >= 0) excludedCols.add(idx);
  });

  const colTiers = new Map<number, ValueColumnTier>();
  const maxCols = Math.max(
    headers.length,
    ...rawRows.slice(headerRowIdx, headerRowIdx + 25).map((r) => (r ?? []).length),
  );
  for (let c = 0; c < maxCols; c++) {
    const tier = classifyValueColumnTier(headers[c] ?? '', c, excludedCols);
    if (tier) colTiers.set(c, tier);
  }

  const retailColumns = collectRetailColumns(headers, excludedCols);
  if (col.retailPrice >= 0 && !retailColumns.some((rc) => rc.idx === col.retailPrice)) {
    const hdr = cleanStr(headers[col.retailPrice]);
    const stripped = stripHeaderDecorations(hdr);
    const isExt =
      matchesAnyHeaderCandidate(hdr, EXTENDED_RETAIL_HEADERS) ||
      /\b(?:total|totale|ext|extended|amount|value|valore|importo)\b/i.test(stripped);
    retailColumns.unshift({idx: col.retailPrice, kind: isExt ? 'extended' : 'unit', priority: 5});
  }

  const candidateItems: ParsedItemCandidateRow[] = [];
  const footerSummaryRows: Array<{
    rowIdx: number;
    rowArr: unknown[];
    label: string;
    isGrandTotal: boolean;
    isSubtotal: boolean;
    isDiscount: boolean;
  }> = [];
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

    const matchedSummaryLabel =
      [firstCell, rawStyleName, rawStyleCell, ...r.map((c) => cleanStr(c))].find(
        (txt) => txt && SUMMARY_ROW_RE.test(txt),
      ) ?? '';
    const isSubtotalRow = Boolean(
      matchedSummaryLabel && SUBTOTAL_ROW_RE.test(matchedSummaryLabel),
    );
    const isDiscountRow = Boolean(
      matchedSummaryLabel && DISCOUNT_ROW_RE.test(matchedSummaryLabel),
    );
    const isGrandTotalRow = Boolean(
      matchedSummaryLabel &&
        !isSubtotalRow &&
        !isDiscountRow &&
        GRAND_TOTAL_ROW_RE.test(matchedSummaryLabel),
    );

    const isBlankItemIdentity =
      !rawStyleName && !rawStyleCell && !rawColorName && !rawColorCode;

    if (
      SUMMARY_ROW_RE.test(firstCell) ||
      SUMMARY_ROW_RE.test(rawStyleName) ||
      SUMMARY_ROW_RE.test(rawStyleCell) ||
      isSubtotalRow ||
      isDiscountRow ||
      isGrandTotalRow ||
      isBlankItemIdentity
    ) {
      if (isGrandTotalRow || isSubtotalRow || isDiscountRow) {
        footerSummaryRows.push({
          rowIdx: i,
          rowArr: r,
          label: matchedSummaryLabel,
          isGrandTotal: isGrandTotalRow,
          isSubtotal: isSubtotalRow,
          isDiscount: isDiscountRow,
        });
      }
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

    const origColVal =
      col.origValue >= 0 ? parseNumericValue(readCell(i, col.origValue, r)) : 0;

    // Only accept 0-unit rows when an explicit extended total column has a positive monetary amount
    let hasPositiveExtendedValue = origColVal > 0;
    if (!hasPositiveExtendedValue) {
      for (const [cIdx, tier] of colTiers.entries()) {
        if (tier === 'net_extended' || tier === 'extended' || tier === 'gross_extended') {
          if (parseNumericValue(readCell(i, cIdx, r)) > 0) {
            hasPositiveExtendedValue = true;
            break;
          }
        }
      }
    }

    // Skip 0-unit catalog rows (common in JOOR Excel Order exports containing the full linesheet)
    if (units <= 0 && !hasPositiveExtendedValue) {
      skippedZeroRows++;
      continue;
    }

    const rawDiscount =
      col.discount >= 0 ? readCell(i, col.discount, r) : null;
    const discountFrac = readCellDiscountFraction(
      rawDiscount,
      sheet,
      i + rowOffset,
      col.discount,
    );

    candidateItems.push({
      rowIdx: i,
      rowArr: r,
      units,
      sizeUnits,
      rawStyleName,
      rawStyleCell,
      rawColorName,
      rawColorCode,
      origColVal,
      discountFrac,
    });
  }

  if (candidateItems.length === 0 && skippedZeroRows > 0) {
    throw new Error(
      'Nessun articolo ordinato trovato nel file (tutte le righe hanno 0 pezzi).',
    );
  }

  const declaredSummary = extractWorkbookDeclaredSummary({
    rawRows,
    headerRowIdx,
    footerSummaryRows,
    colUnits: col.units,
    colBulk: col.bulk,
    sizeCols,
    colTiers,
    sheet,
    rowOffset,
    workbook: options?.workbook,
    primarySheetName: options?.sheetName,
  });

  const verification = verifyAndSelectOrderValues({
    itemRows: candidateItems,
    headers,
    colTiers,
    colOrigValue: col.origValue,
    colDiscount: col.discount,
    declared: declaredSummary,
    sheet,
    rowOffset,
  });

  const rows: OrderRow[] = [];
  const imageByStyleColor = new Map<string, string>();
  const imageByStyle = new Map<string, string>();
  let fileRows = 0;
  let fileUnits = 0;
  let fileValue = 0;

  const readSheetRetailNumber = (rowIdx: number, rowArr: unknown[], cIdx: number): number => {
    const rawVal = readCell(rowIdx, cIdx, rowArr);
    const parsedVal = parseNumericValue(rawVal);
    if (parsedVal > 0) return parsedVal;
    if (sheet) {
      const absRow = rowIdx + rowOffset;
      const addr = XLSX.utils.encode_cell({r: absRow, c: cIdx});
      const cell = sheet[addr] as XLSX.CellObject | undefined;
      if (cell && typeof cell.f === 'string' && cell.f.trim()) {
        const evalVal = evaluateSimpleFormulaExpression(cell.f, sheet, new Set([addr]));
        if (evalVal > 0) return evalVal;
      }
    }
    return 0;
  };

  // Resolve ambiguous bare 'Retail' columns once using multi-unit rows vs verified cost
  const ambiguousExtendedMap = new Map<number, boolean>();
  for (const rc of retailColumns) {
    if (rc.kind !== 'ambiguous') continue;
    let unitVotes = 0;
    let extVotes = 0;
    for (let cIdxCheck = 0; cIdxCheck < candidateItems.length; cIdxCheck++) {
      const cand = candidateItems[cIdxCheck];
      if (cand.units < 2) continue;
      const rowCost = verification.chosenValues[cIdxCheck] ?? 0;
      if (rowCost <= 0) continue;
      const rVal = readSheetRetailNumber(cand.rowIdx, cand.rowArr, rc.idx);
      if (rVal <= 0) continue;
      if (rVal <= rowCost * 1.15 && rVal * cand.units >= rowCost * 1.25) {
        unitVotes++;
      } else if (rVal >= rowCost * 1.25) {
        extVotes++;
      }
    }
    ambiguousExtendedMap.set(rc.idx, extVotes > unitVotes);
  }

  for (let idx = 0; idx < candidateItems.length; idx++) {
    const item = candidateItems[idx];
    const i = item.rowIdx;
    const r = item.rowArr;
    const units = item.units;
    const value = verification.chosenValues[idx] ?? 0;
    const origValue = verification.chosenOrigValues[idx] ?? value;

    fileRows++;
    fileUnits += units;
    fileValue += value;

    const [rawStyleStr = '', splitOrderColor = ''] =
      item.rawStyleCell.split(/\|+|;\|+/);
    const styleNumber = normalizeDigits(rawStyleStr);
    const rawStyleNumber = normalizeAlphaNum(rawStyleStr);
    const styleName = item.rawStyleName;

    const colorFromCode =
      extractColorDigitsFromLabel(splitOrderColor) ||
      extractColorDigitsFromLabel(item.rawColorCode);
    const colorFromName = extractColorDigitsFromLabel(item.rawColorName);
    const colorDigits = colorFromCode || colorFromName;
    const altColorCode = colorFromName || colorFromCode;
    const displayColorName = pickDescriptiveColorLabel(
      item.rawColorCode,
      item.rawColorName,
    ).replace(/\s+/g, ' ');

    const sheetRowIdx = i + rowOffset;
    const rawImageCell = readCell(i, col.image, r);
    const cellImg = sheet
      ? extractUrlFromCell(sheet, sheetRowIdx, col.image, rawImageCell)
      : sanitizeImageUrl(rawImageCell);
    const truthImg = resolveTruthItemPhoto({
      identifier: item.rawStyleCell.includes('|') ? item.rawStyleCell : undefined,
      idJoor: rawStyleStr,
      foto: splitOrderColor || item.rawColorCode || item.rawColorName,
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
    const rowRetailer = sanitizeCustomerCandidate(rawRowRetailer);
    const rawRowCountry = cleanStr(readCell(i, col.country, r));
    const rowCountry =
      rawRowCountry && !NON_CUSTOMER_VALUE_RE.test(rawRowCountry)
        ? rawRowCountry
        : '';

    let retailValue: number | undefined;
    if (retailColumns.length > 0) {
      let fallbackExtendedRetail: number | undefined;
      for (const rc of retailColumns) {
        const rNum = readSheetRetailNumber(i, r, rc.idx);
        if (rNum <= 0) continue;
        if (rc.kind === 'extended') {
          if (units >= 2 && value > 0 && rNum < value * 1.05) {
            if (fallbackExtendedRetail === undefined) fallbackExtendedRetail = rNum;
            continue;
          }
          retailValue = rNum;
          break;
        }
        const treatAsExt =
          rc.kind === 'ambiguous' ? Boolean(ambiguousExtendedMap.get(rc.idx)) : false;
        retailValue = treatAsExt ? rNum : units > 0 ? rNum * units : rNum;
        break;
      }
      if (retailValue === undefined && fallbackExtendedRetail !== undefined) {
        retailValue = fallbackExtendedRetail;
      }
    }

    const rowSeasonRaw =
      col.season >= 0 ? cleanStr(readCell(i, col.season, r)) : '';
    const fileSeasonMatch =
      rowSeasonRaw ||
      (options?.fileName?.match(/\b((?:FW|SS|AI|PE)\s*\d{2,4})\b/i)?.[1] ?? '');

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
      sizeUnits: item.sizeUnits,
      retailValue,
      season: fileSeasonMatch || undefined,
    });
  }

  // Backfill image and missing unit Retail across rows sharing the same Style Number + Color (or Style Number / Name) within this sheet
  const unitRetailByKey = new Map<string, number>();
  const unitRetailByStyle = new Map<string, number>();
  const unitRetailByName = new Map<string, number>();
  for (const row of rows) {
    if (typeof row.retailValue === 'number' && row.retailValue > 0 && row.units > 0) {
      const unitR = row.retailValue / row.units;
      if (row.styleNumber && row.colorCode) {
        const k = `${row.styleNumber}|${row.colorCode}`;
        if (!unitRetailByKey.has(k)) unitRetailByKey.set(k, unitR);
      }
      if (row.styleNumber && !unitRetailByStyle.has(row.styleNumber)) {
        unitRetailByStyle.set(row.styleNumber, unitR);
      }
      const normNm = normalizeToken(row.styleName);
      if (normNm && !unitRetailByName.has(normNm)) {
        unitRetailByName.set(normNm, unitR);
      }
    }
  }

  for (const row of rows) {
    if (!row.image) {
      const styleColorTextKey = `${row.styleNumber || normalizeToken(row.styleName)}|${normalizeToken(row.colorName)}`;
      const styleKey = row.styleNumber || normalizeToken(row.styleName);
      row.image =
        imageByStyleColor.get(styleColorTextKey) ||
        imageByStyle.get(styleKey) ||
        '';
    }
    if ((row.retailValue === undefined || row.retailValue <= 0) && row.units > 0) {
      const k = row.styleNumber && row.colorCode ? `${row.styleNumber}|${row.colorCode}` : '';
      const normNm = normalizeToken(row.styleName);
      const unitR =
        (k ? unitRetailByKey.get(k) : undefined) ??
        (row.styleNumber ? unitRetailByStyle.get(row.styleNumber) : undefined) ??
        (normNm ? unitRetailByName.get(normNm) : undefined);
      if (unitR && unitR > 0) {
        row.retailValue = unitR * row.units;
      }
    }
  }

  const declaredUnits = declaredSummary.declaredUnits;
  const declaredValue = verification.resolvedDeclaredValue;

  let declaredMatch: boolean | null = null;
  if (declaredUnits !== null && declaredValue !== null) {
    declaredMatch =
      Math.abs(fileUnits - declaredUnits) < 0.001 &&
      Math.abs(fileValue - declaredValue) < 0.05;
  } else if (declaredValue !== null) {
    declaredMatch = Math.abs(fileValue - declaredValue) < 0.05;
  } else if (declaredUnits !== null) {
    // Do NOT report full green verified status when monetary value wasn't declared in the document; flag mismatch if units fail
    declaredMatch = Math.abs(fileUnits - declaredUnits) < 0.001 ? null : false;
  }

  const sourceFiles: SourceOrderFileStat[] | undefined = options?.fileName
    ? [
        {
          fileName: options.fileName,
          fileRows,
          parsedRows: rows.length,
          units: fileUnits,
          value: fileValue,
          declaredUnits,
          declaredValue,
          declaredMatch,
          valueSource: verification.valueSource,
          verificationAttempts: verification.verificationAttempts,
        },
      ]
    : undefined;

  return {
    rows,
    stats: {
      fileRows,
      parsedRows: rows.length,
      fileUnits,
      fileValue,
      sourceFiles,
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

function extractWorkbookRetailLookup(
  wb: XLSX.WorkBook,
  primarySheetName?: string,
): {
  byKey: Map<string, number>;
  byStyle: Map<string, number>;
  byName: Map<string, number>;
} {
  const byKey = new Map<string, number>();
  const byStyle = new Map<string, number>();
  const byName = new Map<string, number>();
  if (wb.SheetNames.length <= 1) return {byKey, byStyle, byName};

  for (const sName of wb.SheetNames) {
    if (primarySheetName && sName === primarySheetName) continue;
    const ws = wb.Sheets[sName];
    if (!ws) continue;
    const sOffset = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']).s.r : 0;
    const sRows = XLSX.utils.sheet_to_json<unknown[]>(ws, {
      header: 1,
      defval: null,
    });
    if (sRows.length < 2) continue;

    let hdrIdx = -1;
    for (let r = 0; r < Math.min(40, sRows.length); r++) {
      const rowStrs = (sRows[r] ?? []).map((c) => String(c ?? ''));
      const retailMatches = collectRetailColumns(rowStrs, new Set());
      const stNumCol = findHeaderIndex(rowStrs, [
        'Style Number',
        'Style #',
        'Style Code',
        'ID Joor',
        'Style Name',
        'Model',
        'Modello',
      ]);
      if (retailMatches.length > 0 && stNumCol >= 0) {
        hdrIdx = r;
        break;
      }
    }
    if (hdrIdx < 0) continue;

    const sHeaders = (sRows[hdrIdx] ?? []).map((c) => String(c ?? ''));
    const cStyleNum = findHeaderIndex(sHeaders, [
      'Style Number',
      'Style #',
      'Style Code',
      'ID Joor',
      'Identifier',
    ]);
    const cStyleName = findHeaderIndex(sHeaders, [
      'Style Name',
      'Model',
      'Model Name',
      'Style',
      'Modello',
    ]);
    const cColorCode = findHeaderIndex(sHeaders, ['Color Code', 'Color #', 'Color']);
    const cUnits = findHeaderIndex(sHeaders, [
      'Units',
      'Total Units',
      'Ordered Units',
      'Qty',
      'Quantity',
      'Pcs',
      'Pezzi',
    ]);
    const excl = new Set<number>();
    [cStyleNum, cStyleName, cColorCode, cUnits].forEach((c) => {
      if (c >= 0) excl.add(c);
    });
    const retailCols = collectRetailColumns(sHeaders, excl);
    if (retailCols.length === 0) continue;

    for (let r = hdrIdx + 1; r < sRows.length; r++) {
      const rowArr = sRows[r] ?? [];
      const rawStNum = cStyleNum >= 0 ? cleanStr(readCellRaw(ws, r + sOffset, cStyleNum, rowArr)) : '';
      const rawStNm = cStyleName >= 0 ? cleanStr(readCellRaw(ws, r + sOffset, cStyleName, rowArr)) : '';
      const rawCol = cColorCode >= 0 ? cleanStr(readCellRaw(ws, r + sOffset, cColorCode, rowArr)) : '';
      const rowUnits = cUnits >= 0 ? parseNumericValue(readCellRaw(ws, r + sOffset, cUnits, rowArr)) : 0;

      const [stPart = '', splitCol = ''] = rawStNum.split(/\|+|;\|+/);
      const stDigits = normalizeDigits(stPart);
      const colDigits =
        extractColorDigitsFromLabel(splitCol) || extractColorDigitsFromLabel(rawCol);
      if (!stDigits && !rawStNm) continue;

      let unitRetail = 0;
      for (const rc of retailCols) {
        const rawR = readCellRaw(ws, r + sOffset, rc.idx, rowArr);
        let rVal = parseNumericValue(rawR);
        if (rVal <= 0) {
          const addr = XLSX.utils.encode_cell({r: r + sOffset, c: rc.idx});
          const cell = ws[addr] as XLSX.CellObject | undefined;
          if (cell && typeof cell.f === 'string' && cell.f.trim()) {
            rVal = evaluateSimpleFormulaExpression(cell.f, ws, new Set([addr]));
          }
        }
        if (rVal > 0) {
          unitRetail = rc.kind === 'extended' && rowUnits > 1 ? rVal / rowUnits : rVal;
          break;
        }
      }
      if (unitRetail <= 0) continue;

      if (stDigits && colDigits) {
        const k = `${stDigits}|${colDigits}`;
        if (!byKey.has(k)) byKey.set(k, unitRetail);
      }
      if (stDigits && !byStyle.has(stDigits)) byStyle.set(stDigits, unitRetail);
      const normNm = normalizeToken(rawStNm);
      if (normNm && !byName.has(normNm)) byName.set(normNm, unitRetail);
    }
  }
  return {byKey, byStyle, byName};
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

  const wb = XLSX.read(buffer, {type: 'array', sheetStubs: true, cellFormula: true});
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
      workbook: wb,
      sheetName,
    });
    if (
      wb.SheetNames.length > 1 &&
      result.rows.some((row) => (row.retailValue === undefined || row.retailValue <= 0) && row.units > 0)
    ) {
      const wbRetail = extractWorkbookRetailLookup(wb, sheetName);
      for (const row of result.rows) {
        if ((row.retailValue === undefined || row.retailValue <= 0) && row.units > 0) {
          const k = row.styleNumber && row.colorCode ? `${row.styleNumber}|${row.colorCode}` : '';
          const normNm = normalizeToken(row.styleName);
          const unitR =
            (k ? wbRetail.byKey.get(k) : undefined) ??
            (row.styleNumber ? wbRetail.byStyle.get(row.styleNumber) : undefined) ??
            (normNm ? wbRetail.byName.get(normNm) : undefined);
          if (unitR && unitR > 0) {
            row.retailValue = unitR * row.units;
          }
        }
      }
    }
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
  options?: {preserveBlobUrls?: boolean; fileName?: string},
): {
  rows: OrderRow[];
  stats: OrderStats;
} {
  const pdfFileName = options?.fileName;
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
  ): {units: number; value: number; retailValue?: number} => {
    const tail = line.slice(afterIdx);
    let retailValue: number | undefined;
    const extRetailMatch = tail.match(
      /(?:Total\s*Retail|Ext(?:ended)?\s*Retail|Totale\s*Retail|Valore\s*Retail)\s*[:\-]?\s*(?:€|\bEUR\b|\$|\bUSD\b)?\s*([\d.,]+)/i,
    );
    const unitRetailMatch = tail.match(
      /(?:Sugg\.?\s*Retail|Suggested\s*Retail|Retail(?:\s*Price)?|SRP|MSRP|RRP|Prezzo\s*(?:Retail|Consigliato|Pubblico))\s*[:\-]?\s*(?:€|\bEUR\b|\$|\bUSD\b)?\s*([\d.,]+)/i,
    );

    const cleanedTailForWholesale = tail
      .replace(
        /(?:Total\s*Retail|Ext(?:ended)?\s*Retail|Totale\s*Retail|Valore\s*Retail|Sugg\.?\s*Retail|Suggested\s*Retail|Retail(?:\s*Price)?|SRP|MSRP|RRP|Prezzo\s*(?:Retail|Consigliato|Pubblico))\s*[:\-]?\s*(?:€|\bEUR\b|\$|\bUSD\b)?\s*[\d.,]+(?:\s*(?:€|\bEUR\b|\$|\bUSD\b))?/gi,
        ' ',
      )
      .trim();

    let value = 0;
    const prefixCurr = cleanedTailForWholesale.match(/(?:€|\bEUR\b|\$|\bUSD\b)\s*([\d.,]+)/i);
    const suffixCurr = cleanedTailForWholesale.match(/([\d.,]+)\s*(?:€|\bEUR\b|\$|\bUSD\b)/i);
    if (prefixCurr) {
      value = parseNumericValue(prefixCurr[1]);
    } else if (suffixCurr) {
      value = parseNumericValue(suffixCurr[1]);
    }

    let units = 0;
    const explicitUnits = cleanedTailForWholesale.match(
      /(?:Units|Qty|Total\s*Units|Pcs|Qta|Pezzi)\s*[:\-]?\s*(\d+)/i,
    );
    if (explicitUnits) {
      units = parseNumericValue(explicitUnits[1]);
    } else {
      const cleanedTail = cleanedTailForWholesale.replace(/\(\d{3,4}(?:\s+\d{3,4})*\)/g, ' ');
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

    if (extRetailMatch?.[1]) {
      const r = parseNumericValue(extRetailMatch[1]);
      if (r > 0) retailValue = r;
    } else if (unitRetailMatch?.[1]) {
      const ur = parseNumericValue(unitRetailMatch[1]);
      if (ur > 0) retailValue = units > 0 ? ur * units : ur;
    }
    return {units, value, retailValue};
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

        let {units, value, retailValue} = extractMetricsFromLine(
          line,
          (m.index ?? 0) + m[0].length,
        );
        if (units === 0 && value === 0 && i + 1 < lines.length) {
          const nextMetrics = extractMetricsFromLine(lines[i + 1], 0);
          units = nextMetrics.units;
          value = nextMetrics.value;
          if (retailValue === undefined) retailValue = nextMetrics.retailValue;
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
          retailValue,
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
      let {units, value, retailValue} = extractMetricsFromLine(line, 0);
      if (units === 0 && value === 0 && i + 1 < lines.length) {
        const nextMetrics = extractMetricsFromLine(lines[i + 1], 0);
        units = nextMetrics.units;
        value = nextMetrics.value;
        if (retailValue === undefined) retailValue = nextMetrics.retailValue;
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
        retailValue,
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
      sourceFiles: pdfFileName
        ? [
            {
              fileName: pdfFileName,
              fileRows,
              parsedRows: rows.length,
              units: fileUnits,
              value: fileValue,
              declaredUnits: null,
              declaredValue: null,
              declaredMatch: null,
            },
          ]
        : undefined,
    },
  };
}

export async function parseOrderPdf(
  buffer: ArrayBuffer,
  options?: {fileName?: string},
): Promise<{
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

  const result = parseOrderPdfLines(allLines, {
    preserveBlobUrls: true,
    fileName: options?.fileName,
  });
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
    return parseOrderPdf(await file.arrayBuffer(), {fileName: file.name});
  }
  return parseOrderXlsx(await file.arrayBuffer(), parseOpts);
}

export async function extractOrderFileCustomerName(
  file: File,
  fallbackArchiveName?: string,
): Promise<string> {
  const lower = file.name.toLowerCase();
  try {
    if (lower.endsWith('.csv') || lower.endsWith('.txt') || lower.endsWith('.tsv')) {
      const cleanedCsv = (await file.text()).replace(/^\uFEFF/, '');
      const delimiter = detectCsvDelimiter(cleanedCsv);
      const parsed = Papa.parse<unknown[]>(cleanedCsv, {
        delimiter,
        header: false,
        skipEmptyLines: false,
      });
      const rawRows = parsed.data ?? [];
      const headerRowIdx = findOrderHeaderRowIndex(rawRows);
      const meta = extractOrderSheetMetadata(rawRows, headerRowIdx, file.name);
      if (meta.retailer) return meta.retailer;
      const headers = (rawRows[headerRowIdx] ?? []).map((h) => String(h ?? ''));
      const retailerCol = findHeaderIndex(headers, [
        'retailer',
        'retailer name',
        'customer',
        'customer name',
        'client',
        'client name',
        'cliente',
        'ragione sociale',
      ]);
      if (retailerCol >= 0) {
        for (let r = headerRowIdx + 1; r < Math.min(rawRows.length, headerRowIdx + 25); r++) {
          const val = cleanStr((rawRows[r] ?? [])[retailerCol]);
          if (isUsableCustomerValue(val)) return val;
        }
      }
    } else if (lower.endsWith('.xls') || lower.endsWith('.xlsx')) {
      const buffer = await file.arrayBuffer();
      if (isPlainTextSpreadsheetBuffer(buffer)) {
        const text = new TextDecoder('utf-8').decode(buffer).replace(/^\uFEFF/, '');
        const delimiter = detectCsvDelimiter(text);
        const parsed = Papa.parse<unknown[]>(text, {
          delimiter,
          header: false,
          skipEmptyLines: false,
        });
        const rawRows = parsed.data ?? [];
        const headerRowIdx = findOrderHeaderRowIndex(rawRows);
        const meta = extractOrderSheetMetadata(rawRows, headerRowIdx, file.name);
        if (meta.retailer) return meta.retailer;
      } else {
        const wb = XLSX.read(buffer, {type: 'array'});
        const workbookCustomerMeta = extractCustomerDetailsFromWorkbook(wb);
        if (workbookCustomerMeta.retailer) return workbookCustomerMeta.retailer;
        const sheetName = pickBestOrderSheetName(wb);
        const sheet = sheetName ? wb.Sheets[sheetName] : undefined;
        if (sheet) {
          const rawRows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
            header: 1,
            defval: null,
          });
          const headerRowIdx = findOrderHeaderRowIndex(rawRows);
          const meta = extractOrderSheetMetadata(
            rawRows,
            headerRowIdx,
            file.name,
            workbookCustomerMeta,
            sheet,
          );
          if (meta.retailer) return meta.retailer;
          const headers = (rawRows[headerRowIdx] ?? []).map((h) => String(h ?? ''));
          const retailerCol = findHeaderIndex(headers, [
            'retailer',
            'retailer name',
            'customer',
            'customer name',
            'client',
            'client name',
            'cliente',
            'ragione sociale',
          ]);
          if (retailerCol >= 0) {
            for (let r = headerRowIdx + 1; r < Math.min(rawRows.length, headerRowIdx + 25); r++) {
              const val = cleanStr((rawRows[r] ?? [])[retailerCol]);
              if (isUsableCustomerValue(val)) return val;
            }
          }
        }
      }
    }
  } catch {
    // Ignore lightweight inspection failures; full parse handles errors explicitly
  }

  return (
    extractRetailerFromFileName(file.name) ||
    extractRetailerFromFileName(fallbackArchiveName) ||
    ''
  );
}

export interface OrderFilePreview {
  customerName: string;
  fileRows: number;
  units: number;
  value: number;
  declaredUnits: number | null;
  declaredValue: number | null;
  declaredMatch: boolean | null;
  valueSource?: string;
  verificationAttempts?: number;
  error?: string;
}

export async function inspectOrderFilePreview(
  file: File,
  fallbackArchiveName?: string,
): Promise<OrderFilePreview> {
  const customerName = await extractOrderFileCustomerName(file, fallbackArchiveName);
  const tempBlobUrls: string[] = [];
  try {
    const parsed = await parseOrderFile(file, {
      preserveBlobUrls: true,
      blobUrlSink: tempBlobUrls,
    });
    const src = parsed.stats.sourceFiles?.[0];
    return {
      customerName,
      fileRows: parsed.stats.parsedRows,
      units: parsed.stats.fileUnits,
      value: parsed.stats.fileValue,
      declaredUnits: src?.declaredUnits ?? null,
      declaredValue: src?.declaredValue ?? null,
      declaredMatch: src?.declaredMatch ?? null,
      valueSource: src?.valueSource,
      verificationAttempts: src?.verificationAttempts,
    };
  } catch (err) {
    return {
      customerName,
      fileRows: 0,
      units: 0,
      value: 0,
      declaredUnits: null,
      declaredValue: null,
      declaredMatch: null,
      error: err instanceof Error ? err.message : 'Formato non valido',
    };
  } finally {
    revokeUrlList(tempBlobUrls);
  }
}

export async function parseOrderXlsBatch(
  files: File[],
  options?: {customerName?: string; overrideCustomerName?: boolean},
): Promise<{
  rows: OrderRow[];
  stats: OrderStats;
  fileCount: number;
  retailers: string[];
}> {
  if (!files.length) {
    throw new Error('Seleziona almeno un file ordine (.xls, .xlsx o .csv).');
  }
  if (files.length > 6) {
    throw new Error('Puoi caricare al massimo 6 file ordine alla volta.');
  }

  const batchBlobUrls: string[] = [];
  const mergedRows: OrderRow[] = [];
  const sourceFiles: SourceOrderFileStat[] = [];
  const mergedStats: OrderStats = {
    fileRows: 0,
    parsedRows: 0,
    fileUnits: 0,
    fileValue: 0,
    sourceFiles,
  };
  const retailerSet = new Set<string>();
  const customCustomer = options?.customerName?.trim() || '';
  const overrideCustomer = Boolean(options?.overrideCustomerName && customCustomer);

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
        const currentR = row.retailer?.trim();
        const effectiveRetailer = overrideCustomer
          ? customCustomer
          : currentR && currentR !== '—'
            ? currentR
            : customCustomer || row.retailer;
        const nextRow =
          effectiveRetailer !== row.retailer
            ? {...row, retailer: effectiveRetailer}
            : row;
        mergedRows.push(nextRow);
        const r = nextRow.retailer?.trim();
        if (r && r !== '—') retailerSet.add(r);
      }
      mergedStats.fileRows += parsed.stats.fileRows;
      mergedStats.parsedRows += parsed.stats.parsedRows;
      mergedStats.fileUnits += parsed.stats.fileUnits;
      mergedStats.fileValue += parsed.stats.fileValue;
      if (parsed.stats.sourceFiles?.length) {
        sourceFiles.push(...parsed.stats.sourceFiles);
      } else {
        sourceFiles.push({
          fileName: file.name,
          fileRows: parsed.stats.fileRows,
          parsedRows: parsed.stats.parsedRows,
          units: parsed.stats.fileUnits,
          value: parsed.stats.fileValue,
        });
      }
    }
  } catch (err) {
    revokeUrlList(batchBlobUrls);
    throw err;
  }

  replaceActiveEmbeddedBlobUrls(batchBlobUrls);

  // Cross-file backfill of missing Retail values using exact matching SKUs present in other attached files of the same batch
  const batchUnitRetailByKey = new Map<string, number>();
  const batchUnitRetailByStyle = new Map<string, number>();
  const batchUnitRetailByName = new Map<string, number>();
  for (const row of mergedRows) {
    if (typeof row.retailValue === 'number' && row.retailValue > 0 && row.units > 0) {
      const unitR = row.retailValue / row.units;
      if (row.styleNumber && row.colorCode) {
        const k = `${row.styleNumber}|${row.colorCode}`;
        if (!batchUnitRetailByKey.has(k)) batchUnitRetailByKey.set(k, unitR);
      }
      if (row.styleNumber && !batchUnitRetailByStyle.has(row.styleNumber)) {
        batchUnitRetailByStyle.set(row.styleNumber, unitR);
      }
      const normNm = normalizeToken(row.styleName);
      if (normNm && !batchUnitRetailByName.has(normNm)) {
        batchUnitRetailByName.set(normNm, unitR);
      }
    }
  }
  if (batchUnitRetailByKey.size > 0 || batchUnitRetailByStyle.size > 0 || batchUnitRetailByName.size > 0) {
    for (const row of mergedRows) {
      if ((row.retailValue === undefined || row.retailValue <= 0) && row.units > 0) {
        const k = row.styleNumber && row.colorCode ? `${row.styleNumber}|${row.colorCode}` : '';
        const normNm = normalizeToken(row.styleName);
        const unitR =
          (k ? batchUnitRetailByKey.get(k) : undefined) ??
          (row.styleNumber ? batchUnitRetailByStyle.get(row.styleNumber) : undefined) ??
          (normNm ? batchUnitRetailByName.get(normNm) : undefined);
        if (unitR && unitR > 0) {
          row.retailValue = unitR * row.units;
        }
      }
    }
  }

  return {
    rows: mergedRows,
    stats: mergedStats,
    fileCount: files.length,
    retailers: [...retailerSet].sort((a, b) => a.localeCompare(b)),
  };
}

function normalizeSellOutHeaderToken(h: string): string {
  return h
    .replace(/^\uFEFF/, '')
    .replace(/[_\-./]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function guessSellOutColumn(
  headers: string[],
  candidates: string[],
  options?: {
    excludePattern?: RegExp;
    usedHeaders?: Set<string>;
  },
): string {
  const lowered = headers.map((h) => normalizeSellOutHeaderToken(h));
  const isAllowed = (idx: number): boolean => {
    const orig = headers[idx];
    if (options?.usedHeaders?.has(orig)) return false;
    if (options?.excludePattern && options.excludePattern.test(lowered[idx])) {
      return false;
    }
    return true;
  };
  const pick = (idx: number): string => {
    const orig = headers[idx];
    options?.usedHeaders?.add(orig);
    return orig;
  };
  for (const c of candidates) {
    const target = normalizeSellOutHeaderToken(c);
    const idx = lowered.findIndex((h, i) => isAllowed(i) && h === target);
    if (idx >= 0) return pick(idx);
  }
  for (const c of candidates) {
    const target = normalizeSellOutHeaderToken(c);
    const idx = lowered.findIndex((h, i) => isAllowed(i) && h.includes(target));
    if (idx >= 0) return pick(idx);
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

  const usedHeaders = new Set<string>();
  const nonUnitExclude =
    /\b(?:pct|percent\w*|rate|tasso|incidenza|prezzo|price|costo|cost|valore|value|importo|eur|usd|gbp|rub|chf|cad|aud|jpy)\b|[%€$£₽]/i;
  const nonPriceExclude =
    /\b(?:pct|percent\w*|rate|tasso|incidenza|pezzi|pz|qty|units|quantit\w*|venduti|venduto|ordinati|ordinato|giacenza|stock)\b|%/i;

  const mapping: SellOutColumnMap = {
    category: guessSellOutColumn(
      headers,
      [
        'categoria merceologica',
        'categoria',
        'category',
        'macro analisi',
        'macro',
        'reparto',
        'linea',
        'specifica',
        'sottogruppo',
      ],
      {usedHeaders},
    ),
    modelFit: guessSellOutColumn(
      headers,
      [
        'modello',
        'model',
        'style name',
        'style number',
        'style #',
        'style',
        'codice modello',
        'articolo',
        'sku',
        'vestibilità',
        'vestibilita',
        'fit',
        'drop',
      ],
      {usedHeaders},
    ),
    color: guessSellOutColumn(
      headers,
      ['codice colore', 'colore', 'color', 'color code', 'color name', 'variante'],
      {usedHeaders},
    ),
    size: guessSellOutColumn(headers, ['taglia', 'size', 'tg'], {usedHeaders}),
    purchased: guessSellOutColumn(
      headers,
      [
        'pezzi ordinati sell in',
        'pezzi ordinati',
        'pezzi acquistati',
        'acquistato',
        'comprati',
        'comprato',
        'purchased',
        'bought',
        'ordinati',
        'ordinato',
        'carico',
        'caricato',
        'sell in pz',
        'sell in',
        'sellin',
        'qty bought',
        'units',
      ],
      {excludePattern: nonUnitExclude, usedHeaders},
    ),
    sold: guessSellOutColumn(
      headers,
      [
        'pezzi venduti sell out',
        'pezzi venduti',
        'venduto',
        'venduti',
        'sold',
        'qty sold',
        'sell out pz',
        'sell out',
        'sales',
      ],
      {excludePattern: nonUnitExclude, usedHeaders},
    ),
    soldFullPrice: guessSellOutColumn(
      headers,
      [
        'venduto prezzo pieno',
        'venduto a prezzo pieno',
        'venduto pp',
        'pezzi venduti prezzo pieno',
        'full price sold',
        'full-price sold',
        'sold full price',
        'fp sold',
        'full price units',
        'full price',
      ],
      {excludePattern: nonUnitExclude, usedHeaders},
    ),
    stock: guessSellOutColumn(
      headers,
      ['giacenza attuale pz', 'giacenza attuale', 'giacenza', 'stock', 'inventory', 'on hand', 'residuo', 'remaining'],
      {excludePattern: nonUnitExclude, usedHeaders},
    ),
    retailPrice: guessSellOutColumn(
      headers,
      [
        'prezzo sell out eur',
        'prezzo sell out',
        'prezzo retail eur',
        'prezzo retail',
        'retail price',
        'retail',
        'prezzo vendita',
        'prezzo pubblico',
        'listino',
        'msrp',
        'rrp',
        'pvp',
      ],
      {excludePattern: nonPriceExclude, usedHeaders},
    ),
    costPrice: guessSellOutColumn(
      headers,
      [
        'costo sell in eur',
        'costo sell in',
        'prezzo acquisto',
        'costo unitario',
        'costo',
        'cost',
        'wholesale',
        'unit cost',
      ],
      {excludePattern: nonPriceExclude, usedHeaders},
    ),
    season: guessSellOutColumn(headers, ['stagione', 'season', 'collezione'], {usedHeaders}),
    saleWeek: guessSellOutColumn(
      headers,
      ['settimana esaurimento', 'settimana', 'week', 'weeks', 'settimane'],
      {usedHeaders},
    ),
    store: guessSellOutColumn(
      headers,
      [
        'nome punto vendita',
        'punto vendita',
        'codice negozio',
        'negozio',
        'store',
        'cluster',
        'shop',
        'retailer',
        'cliente',
      ],
      {usedHeaders},
    ),
  };

  return {
    fileName: file.name,
    headers,
    rows: rawObjects,
    mapping,
  };
}
