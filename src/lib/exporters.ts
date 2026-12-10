import ExcelJS from 'exceljs';
import {jsPDF} from 'jspdf';
import type {
  AuditAnalysisResult,
  AuditRowResult,
  CollectionAnalysis,
  LookAnalysis,
  OrderReportReconciliation,
  OrderRow,
  OrderStats,
  PmColorClass,
  RefRow,
  ReportTableRow,
  SellOutRow,
} from '../types/garderobe';
import type {
  ColorMatrixAnalysis,
  DepthAssortmentAnalysis,
  IdealCurveConfig,
  SizeCurveAnalysis,
  TopBottomOrderedGarderobeBlock,
  TopBottomRatioAnalysis,
  TopBottomSkuItem,
  WhatIfSimulationResult,
} from './productManager';
import type {PmLang} from './pmI18n';
import {analyzeCollection, compareLooksForDisplay} from './analysis';
import {
  analyzeColorMatrix,
  analyzeSizeCurve,
  analyzeTopBottomRatio,
} from './productManager';
import {computePmBlueprintReport, type PmBlueprintReport} from './pmBlueprint';
import {
  buildBlueprintPdfFilename,
  buildRevisedOrderExcelFilename,
  buildRevisedOrderWorkbook,
  renderBlueprintPdfDocument,
} from './pmBlueprintExporter';

interface CachedImage {
  dataUrl: string;
  buffer: ArrayBuffer;
  extension: 'png' | 'jpeg';
  width: number;
  height: number;
  alias: string;
  placeholder: boolean;
}

const DEFAULT_GARMENT_RATIO_W = 145;
const DEFAULT_GARMENT_RATIO_H = 156;
const PDF_IMAGE_MAX_DIM = 200;
const PDF_JPEG_QUALITY = 0.6;
const PDF_PROXY_WIDTH = 220;
const PDF_PROXY_QUALITY = 62;

const PLACEHOLDER_B64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mPU0DD4DwACWwFbtc0Y0AAAAABJRU5ErkJggg==';

function base64ToArrayBuffer(b64: string): ArrayBuffer {
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    bytes[i] = bin.charCodeAt(i);
  }
  return bytes.buffer;
}

function makeImageAlias(src: string): string {
  let h = 2166136261;
  for (let i = 0; i < src.length; i++) {
    h ^= src.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return `img_${(h >>> 0).toString(36)}`;
}

const PLACEHOLDER_IMAGE: CachedImage = {
  dataUrl: `data:image/png;base64,${PLACEHOLDER_B64}`,
  buffer: base64ToArrayBuffer(PLACEHOLDER_B64),
  extension: 'png',
  width: DEFAULT_GARMENT_RATIO_W,
  height: DEFAULT_GARMENT_RATIO_H,
  alias: 'placeholder',
  placeholder: true,
};

const imageCache = new Map<string, Promise<CachedImage>>();

export function getDisplayImageUrl(
  src: string,
  opts?: {width?: number; quality?: number},
): string {
  if (!src) return '';
  if (
    src.startsWith('/src/assets/') ||
    src.startsWith('data:') ||
    src.startsWith('blob:')
  ) {
    return src;
  }
  const params = new URLSearchParams({url: src});
  if (opts?.width && opts.width > 0) {
    params.set('w', String(Math.round(opts.width)));
  }
  if (opts?.quality && opts.quality > 0) {
    params.set('q', String(Math.round(opts.quality)));
  }
  return `/api/public/img?${params.toString()}`;
}

async function readImageDimensions(
  blob: Blob,
  dataUrl: string,
): Promise<{width: number; height: number}> {
  if (typeof createImageBitmap !== 'undefined') {
    let bitmap: ImageBitmap | null = null;
    try {
      bitmap = await createImageBitmap(blob);
      if (bitmap.width > 0 && bitmap.height > 0) {
        return {width: bitmap.width, height: bitmap.height};
      }
    } catch {
      // fall back to HTMLImageElement
    } finally {
      bitmap?.close?.();
    }
  }
  if (typeof Image !== 'undefined') {
    const dims = await new Promise<{width: number; height: number} | null>(
      (resolve) => {
        const img = new Image();
        img.onload = () => {
          if (img.naturalWidth > 0 && img.naturalHeight > 0) {
            resolve({width: img.naturalWidth, height: img.naturalHeight});
          } else {
            resolve(null);
          }
        };
        img.onerror = () => resolve(null);
        img.src = dataUrl;
      },
    );
    if (dims) return dims;
  }
  return {width: DEFAULT_GARMENT_RATIO_W, height: DEFAULT_GARMENT_RATIO_H};
}

function fitContainRect(
  naturalWidth: number,
  naturalHeight: number,
  boxX: number,
  boxY: number,
  boxW: number,
  boxH: number,
): {x: number; y: number; w: number; h: number} {
  const safeW = naturalWidth > 0 ? naturalWidth : DEFAULT_GARMENT_RATIO_W;
  const safeH = naturalHeight > 0 ? naturalHeight : DEFAULT_GARMENT_RATIO_H;
  const scale = Math.min(boxW / safeW, boxH / safeH);
  const w = safeW * scale;
  const h = safeH * scale;
  return {
    x: boxX + (boxW - w) / 2,
    y: boxY + (boxH - h) / 2,
    w,
    h,
  };
}

async function compressDrawableToJpeg(
  source: CanvasImageSource,
  srcW: number,
  srcH: number,
  alias: string,
  maxDim = PDF_IMAGE_MAX_DIM,
  quality = PDF_JPEG_QUALITY,
): Promise<CachedImage | null> {
  if (typeof document === 'undefined' || srcW <= 0 || srcH <= 0) return null;
  const scale = Math.min(1, maxDim / Math.max(srcW, srcH));
  const outW = Math.max(1, Math.round(srcW * scale));
  const outH = Math.max(1, Math.round(srcH * scale));

  const canvas = document.createElement('canvas');
  canvas.width = outW;
  canvas.height = outH;
  const ctx = canvas.getContext('2d');
  if (!ctx) return null;

  ctx.imageSmoothingEnabled = true;
  ctx.imageSmoothingQuality = 'high';
  ctx.fillStyle = '#F7F5F1';
  ctx.fillRect(0, 0, outW, outH);
  ctx.drawImage(source, 0, 0, outW, outH);

  const dataUrl = canvas.toDataURL('image/jpeg', quality);
  const commaIdx = dataUrl.indexOf(',');
  if (commaIdx < 0) return null;
  const buffer = base64ToArrayBuffer(dataUrl.slice(commaIdx + 1));
  return {
    dataUrl,
    buffer,
    extension: 'jpeg',
    width: outW,
    height: outH,
    alias,
    placeholder: false,
  };
}

async function blobToDataUrl(blob: Blob): Promise<string | null> {
  return await new Promise<string | null>((resolve) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result));
    reader.onerror = () => resolve(null);
    reader.readAsDataURL(blob);
  });
}

async function normalizeBlobForPdf(
  blob: Blob,
  alias: string,
): Promise<CachedImage | null> {
  if (typeof document === 'undefined') return null;

  const isJpeg = blob.type.includes('jpeg') || blob.type.includes('jpg');

  if (typeof createImageBitmap !== 'undefined') {
    let bitmap: ImageBitmap | null = null;
    try {
      bitmap = await createImageBitmap(blob, {imageOrientation: 'from-image'});
      if (isJpeg && blob.size <= 35_000 && bitmap.width <= 260 && bitmap.height <= 460) {
        const dataUrl = await blobToDataUrl(blob);
        if (dataUrl) {
          const buffer = await blob.arrayBuffer();
          return {
            dataUrl,
            buffer,
            extension: 'jpeg',
            width: bitmap.width,
            height: bitmap.height,
            alias,
            placeholder: false,
          };
        }
      }
      const compressed = await compressDrawableToJpeg(
        bitmap,
        bitmap.width,
        bitmap.height,
        alias,
      );
      if (compressed) return compressed;
    } catch {
      // fall back to HTMLImageElement
    } finally {
      bitmap?.close?.();
    }
  }

  if (typeof Image !== 'undefined' && typeof URL !== 'undefined') {
    const objectUrl = URL.createObjectURL(blob);
    try {
      const img = await new Promise<HTMLImageElement | null>((resolve) => {
        const el = new Image();
        el.onload = () => resolve(el);
        el.onerror = () => resolve(null);
        el.src = objectUrl;
      });
      if (img && img.naturalWidth > 0 && img.naturalHeight > 0) {
        return await compressDrawableToJpeg(
          img,
          img.naturalWidth,
          img.naturalHeight,
          alias,
        );
      }
    } finally {
      URL.revokeObjectURL(objectUrl);
    }
  }

  return null;
}

async function fetchBlobAsCachedImage(
  url: string,
  alias: string,
  timeoutMs = 15000,
): Promise<{asset: CachedImage | null; httpStatus: number | null}> {
  const controller =
    typeof AbortController !== 'undefined' ? new AbortController() : null;
  const timer = controller ? setTimeout(() => controller.abort(), timeoutMs) : null;
  let httpStatus: number | null = null;
  try {
    const res = await fetch(
      url,
      controller ? {signal: controller.signal} : undefined,
    );
    httpStatus = res.status;
    if (!res.ok) return {asset: null, httpStatus};
    const blob = await res.blob();
    if (!blob.type.startsWith('image/')) return {asset: null, httpStatus};

    // Downscale and JPEG-compress every photo so exported PDFs stay lightweight yet crisp
    const normalized = await normalizeBlobForPdf(blob, alias);
    if (normalized) return {asset: normalized, httpStatus};

    const isJpeg = blob.type.includes('jpeg') || blob.type.includes('jpg');
    const isPng = blob.type.includes('png');
    if (!isPng && !isJpeg) return {asset: null, httpStatus};
    const buffer = await blob.arrayBuffer();
    const dataUrl = await blobToDataUrl(blob);
    if (!dataUrl) return {asset: null, httpStatus};
    const dims = await readImageDimensions(blob, dataUrl);
    return {
      httpStatus,
      asset: {
        dataUrl,
        buffer,
        extension: isPng ? 'png' : 'jpeg',
        width: dims.width,
        height: dims.height,
        alias,
        placeholder: false,
      },
    };
  } catch {
    return {asset: null, httpStatus};
  } finally {
    if (timer) clearTimeout(timer);
  }
}

async function fetchImageAsset(src: string): Promise<CachedImage> {
  const alias = makeImageAlias(src);
  if (src.startsWith('/') || src.startsWith('data:') || src.startsWith('blob:')) {
    const directLocal = await fetchBlobAsCachedImage(src, alias, 12000);
    return directLocal.asset ?? PLACEHOLDER_IMAGE;
  }
  const proxiedLowDef = getDisplayImageUrl(src, {
    width: PDF_PROXY_WIDTH,
    quality: PDF_PROXY_QUALITY,
  });
  const fromProxy = await fetchBlobAsCachedImage(proxiedLowDef, alias, 15000);
  if (fromProxy.asset) return fromProxy.asset;

  if (
    fromProxy.httpStatus === null ||
    fromProxy.httpStatus >= 500 ||
    fromProxy.httpStatus === 429
  ) {
    const retryProxy = await fetchBlobAsCachedImage(proxiedLowDef, alias, 20000);
    if (retryProxy.asset) return retryProxy.asset;
  }

  // Only fall back to direct fetch if the proxy route itself is missing (404/network failure)
  if (
    proxiedLowDef !== src &&
    (fromProxy.httpStatus === null || fromProxy.httpStatus === 404)
  ) {
    const fromDirect = await fetchBlobAsCachedImage(src, alias, 8000);
    if (fromDirect.asset) return fromDirect.asset;
  }
  return PLACEHOLDER_IMAGE;
}

async function preloadImageAssets(urls: string[], concurrency = 6): Promise<void> {
  if (urls.length === 0) return;
  let cursor = 0;
  // Cap concurrency at 6 to match browser HTTP/1.1 per-origin socket limits
  const workerCount = Math.min(Math.max(1, Math.min(concurrency, 6)), urls.length);
  await Promise.all(
    Array.from({length: workerCount}, async () => {
      while (cursor < urls.length) {
        const nextUrl = urls[cursor++];
        await loadImageAsset(nextUrl);
      }
    }),
  );
}

export function loadImageAsset(src: string): Promise<CachedImage> {
  if (!src) return Promise.resolve(PLACEHOLDER_IMAGE);
  const existing = imageCache.get(src);
  if (existing) return existing;
  const promise = fetchImageAsset(src).then((asset) => {
    if (asset.placeholder && imageCache.get(src) === promise) {
      imageCache.delete(src);
    }
    return asset;
  });
  imageCache.set(src, promise);
  return promise;
}

const GOLD_RGB: [number, number, number] = [158, 124, 56];
const ESPRESSO_RGB: [number, number, number] = [43, 32, 24];
const MUTED_RGB: [number, number, number] = [122, 106, 90];
const CREAM_BG_RGB: [number, number, number] = [251, 248, 241];
const CARD_BG_RGB: [number, number, number] = [241, 240, 238];
const MATCHED_GREEN_RGB: [number, number, number] = [48, 122, 82];
const MISSING_RED_RGB: [number, number, number] = [185, 58, 50];
const SOFT_BORDER_RGB: [number, number, number] = [218, 210, 198];

function forceDownloadPdf(doc: jsPDF, filename: string) {
  if (typeof document !== 'undefined' && typeof URL !== 'undefined') {
    try {
      const pdfBytes = doc.output('arraybuffer');
      const blob = new Blob([pdfBytes], {type: 'application/octet-stream'});
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = filename;
      a.rel = 'noopener';
      a.style.display = 'none';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 5000);
      return;
    } catch {
      // fall back to built-in save
    }
  }
  doc.save(filename);
}

function drawPdfHeader(
  doc: jsPDF,
  title: string,
  subtitle: string,
  bannerTag?: string,
  bannerRightNote?: string,
) {
  doc.setFillColor(...ESPRESSO_RGB);
  doc.rect(0, 0, 210, 30, 'F');
  doc.setTextColor(240, 232, 218);
  doc.setFont('times', 'normal');
  doc.setFontSize(22);
  const headingText = bannerTag ? `Garderobe ${bannerTag}` : 'Garderobe';
  doc.text(headingText, 14, 15);
  if (bannerRightNote) {
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8.5);
    doc.setTextColor(...GOLD_RGB);
    doc.text(bannerRightNote, 196, 15, {align: 'right'});
  }
  doc.setFont('times', 'normal');
  doc.setFontSize(9);
  doc.setTextColor(...GOLD_RGB);
  doc.text(title.toUpperCase(), 14, 23);
  doc.setTextColor(...MUTED_RGB);
  doc.setFontSize(8);
  doc.text(subtitle, 196, 23, {align: 'right'});
  doc.setTextColor(...ESPRESSO_RGB);
}

function ensurePdfSpace(
  doc: jsPDF,
  y: number,
  needed: number,
  title: string,
  subtitle: string,
): number {
  if (y + needed > 285) {
    doc.addPage();
    drawPdfHeader(doc, title, subtitle);
    return 42;
  }
  return y;
}

export async function exportGarderobePdf(
  looks: LookAnalysis[],
  meta: {title: string; subtitle: string},
  includeImages = true,
) {
  const doc = new jsPDF({unit: 'mm', format: 'a4', compress: true});
  drawPdfHeader(doc, meta.title, meta.subtitle);
  let y = 42;

  // 20% larger garment slot (22 -> 26.4 mm wide, 27.5 -> 33 mm tall), fitted with natural aspect ratio
  const boxW = 26.4;
  const boxH = 33;
  const stepX = 30;
  const rowStepY = 46;

  for (const look of looks) {
    y = ensurePdfSpace(doc, y, 56, meta.title, meta.subtitle);
    doc.setFont('times', 'normal');
    doc.setFontSize(16);
    doc.text(`Look ${look.look}`, 14, y);
    doc.setFontSize(10);
    doc.setTextColor(...GOLD_RGB);
    doc.text(
      `${look.completeness.toFixed(0)}%  ·  GR ${look.gr}  ·  ${look.units} pcs  ·  EUR ${Math.round(look.value).toLocaleString('it-IT')}`,
      196,
      y,
      {align: 'right'},
    );
    doc.setTextColor(...ESPRESSO_RGB);
    doc.setDrawColor(...GOLD_RGB);
    doc.line(14, y + 2, 196, y + 2);
    y += 8;

    let x = 14;
    const lookImgSrc = look.fotolook || look.lookPhoto;
    if (includeImages && lookImgSrc) {
      const lookImg = await loadImageAsset(lookImgSrc);
      const rect = fitContainRect(
        lookImg.width,
        lookImg.height,
        x,
        y,
        boxW,
        boxH,
      );
      if (!lookImg.placeholder) {
        try {
          doc.addImage(
            lookImg.dataUrl,
            lookImg.extension.toUpperCase(),
            rect.x,
            rect.y,
            rect.w,
            rect.h,
            lookImg.alias,
            'FAST',
          );
        } catch {
          // ignore unsupported image decode
        }
      }
      doc.setDrawColor(...GOLD_RGB);
      doc.rect(rect.x, rect.y, rect.w, rect.h);
      doc.setFontSize(6);
      doc.setTextColor(...GOLD_RGB);
      doc.text(`LOOK ${look.look}`, x, y + boxH + 3);
      doc.setTextColor(...ESPRESSO_RGB);
      x += stepX;
    }

    for (const item of look.items) {
      if (x + boxW > 196) {
        x = 14;
        y += rowStepY;
        y = ensurePdfSpace(doc, y, 48, meta.title, meta.subtitle);
      }

      let frameRect = fitContainRect(
        DEFAULT_GARMENT_RATIO_W,
        DEFAULT_GARMENT_RATIO_H,
        x,
        y,
        boxW,
        boxH,
      );
      if (includeImages && item.ref.photo) {
        const img = await loadImageAsset(item.ref.photo);
        frameRect = fitContainRect(img.width, img.height, x, y, boxW, boxH);
        if (!img.placeholder) {
          try {
            doc.addImage(
              img.dataUrl,
              img.extension.toUpperCase(),
              frameRect.x,
              frameRect.y,
              frameRect.w,
              frameRect.h,
              img.alias,
              'FAST',
            );
          } catch {
            // ignore unsupported image decode
          }
        }
      }

      doc.setDrawColor(220, 210, 195);
      doc.rect(frameRect.x, frameRect.y, frameRect.w, frameRect.h);
      doc.setFontSize(6);
      doc.setTextColor(
        item.matched ? 40 : 170,
        item.matched ? 110 : 60,
        60,
      );
      doc.text(item.matched ? 'MATCHED' : 'MISSING', x, y + boxH + 3);
      doc.setTextColor(...ESPRESSO_RGB);
      doc.text(item.ref.model.slice(0, 19), x, y + boxH + 6.5);
      doc.setTextColor(...MUTED_RGB);
      doc.text(
        `${item.ref.specifica.slice(0, 16)} · ${item.units}pz`,
        x,
        y + boxH + 9.5,
      );
      doc.setTextColor(...ESPRESSO_RGB);
      x += stepX;
    }

    y += 52;
  }

  forceDownloadPdf(doc, `garderobe-${sanitizeFilenameSlug(meta.title)}.pdf`);
}

function drawCreamPdfPageHeader(
  doc: jsPDF,
  title: string,
  subtitle: string,
  bannerTag?: string,
  bannerRightNote?: string,
) {
  doc.setFillColor(...CREAM_BG_RGB);
  doc.rect(0, 0, 210, 297, 'F');
  drawPdfHeader(doc, title, subtitle, bannerTag, bannerRightNote);
}

function ensureCreamPdfSpace(
  doc: jsPDF,
  y: number,
  needed: number,
  title: string,
  subtitle: string,
  bannerTag?: string,
  bannerRightNote?: string,
): number {
  if (y + needed > 286) {
    doc.addPage();
    drawCreamPdfPageHeader(doc, title, subtitle, bannerTag, bannerRightNote);
    return 40;
  }
  return y;
}

export async function exportOrderedLooksPdf(
  looks: LookAnalysis[],
  meta: {title: string; subtitle: string},
): Promise<{exportedCount: number; filename: string}> {
  const isOrderedLook = (l: LookAnalysis) =>
    l.units > 0 || l.items.some((item) => item.matched || item.units > 0);
  const hasOrderedApparel = (l: LookAnalysis) =>
    l.items.some(
      (item) => !item.ref.isAccessory && (item.matched || item.units > 0),
    );

  // Compute Garderobe-level completeness & stats across all looks, then filter ordered looks per Garderobe
  const allByGr = new Map<string, LookAnalysis[]>();
  for (const l of looks) {
    const grKey = l.gr || '—';
    const arr = allByGr.get(grKey) ?? [];
    arr.push(l);
    allByGr.set(grKey, arr);
  }

  interface OrderedGarderobeGroup {
    gr: string;
    completeness: number;
    completeLooks: number;
    totalLooksCount: number;
    units: number;
    value: number;
    apparelLooks: LookAnalysis[];
    accessoriesOnlyLooks: LookAnalysis[];
    allOrderedCount: number;
  }

  const garderobeGroups: OrderedGarderobeGroup[] = [];
  for (const [gr, grLooks] of allByGr.entries()) {
    const orderedInGr = grLooks.filter(isOrderedLook);
    if (orderedInGr.length === 0) continue;

    const apparelLooks = orderedInGr
      .filter(hasOrderedApparel)
      .sort((a, b) => compareLooksForDisplay(a.look, b.look));
    const accessoriesOnlyLooks = orderedInGr
      .filter((l) => !hasOrderedApparel(l))
      .sort((a, b) => compareLooksForDisplay(a.look, b.look));

    const completeness =
      grLooks.reduce((sum, l) => sum + l.completeness, 0) /
      (grLooks.length || 1);
    const completeLooks = grLooks.filter((l) => l.completeness >= 100).length;
    const units = orderedInGr.reduce((sum, l) => sum + l.units, 0);
    const value = orderedInGr.reduce((sum, l) => sum + l.value, 0);

    garderobeGroups.push({
      gr,
      completeness,
      completeLooks,
      totalLooksCount: grLooks.length,
      units,
      value,
      apparelLooks,
      accessoriesOnlyLooks,
      allOrderedCount: orderedInGr.length,
    });
  }

  garderobeGroups.sort(
    (a, b) =>
      b.completeness - a.completeness ||
      b.units - a.units ||
      b.value - a.value ||
      a.gr.localeCompare(b.gr, undefined, {numeric: true}),
  );

  const totalOrderedCount = garderobeGroups.reduce(
    (sum, g) => sum + g.allOrderedCount,
    0,
  );

  const filename = `garderobe-ordered-looks-${sanitizeFilenameSlug(meta.subtitle || 'all')}.pdf`;
  if (totalOrderedCount === 0) {
    return {exportedCount: 0, filename};
  }

  // Preload & compress unique photos in batches so the resulting PDF is lightweight and fast
  const urlsToLoad = new Set<string>();
  for (const group of garderobeGroups) {
    for (const look of [...group.apparelLooks, ...group.accessoriesOnlyLooks]) {
      const lookPhotoUrl = look.lookPhoto || look.fotolook;
      if (lookPhotoUrl) urlsToLoad.add(lookPhotoUrl);
      for (const item of look.items) {
        if (item.ref.photo) urlsToLoad.add(item.ref.photo);
      }
    }
  }
  await preloadImageAssets([...urlsToLoad], 6);

  const doc = new jsPDF({unit: 'mm', format: 'a4', compress: true});

  // Card dimensions (up to 6 cards per row across 14..196mm)
  const cardW = 28.5;
  const cardH = 34.2;
  const stepX = 30.7;
  const rowStepY = 50;

  let y = 37;

  const drawLookHeaderBlock = (look: LookAnalysis, topY: number): number => {
    doc.setDrawColor(...SOFT_BORDER_RGB);
    doc.setLineWidth(0.3);
    doc.line(14, topY, 196, topY);

    const titleY = topY + 7.5;
    doc.setFont('times', 'normal');
    doc.setFontSize(17);
    doc.setTextColor(...ESPRESSO_RGB);
    const lookHeading = `Look ${look.look}`;
    doc.text(lookHeading, 14, titleY);

    // Keep Garderobe number right next to Look title
    const grLabel = `GARDEROBE ${look.gr}`;
    const headingW = doc.getTextWidth(lookHeading);
    const grX = 14 + headingW + 4;
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.5);
    doc.setTextColor(...MUTED_RGB);
    doc.text(grLabel, grX, titleY);
    const grW = doc.getTextWidth(grLabel);
    doc.setDrawColor(...MUTED_RGB);
    doc.setLineWidth(0.2);
    doc.line(grX, titleY + 1, grX + grW, titleY + 1);

    // Right side percentage + stats
    doc.setFont('times', 'normal');
    doc.setFontSize(17);
    doc.setTextColor(...GOLD_RGB);
    doc.text(`${look.completeness.toFixed(0)}%`, 196, titleY - 1, {align: 'right'});

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6.8);
    doc.setTextColor(...MUTED_RGB);
    doc.text(
      `${look.apparelMatched}/${look.apparelTotal} APPAREL  ·  ${look.units} PCS  ·  € ${Math.round(look.value).toLocaleString('it-IT')}`,
      196,
      titleY + 4,
      {align: 'right'},
    );

    return topY + 14.5;
  };

  for (let gIdx = 0; gIdx < garderobeGroups.length; gIdx++) {
    const group = garderobeGroups[gIdx];
    const bannerTag = group.gr;
    const bannerRightNote = `${group.completeness.toFixed(0)}% COMPLETENESS  ·  ${group.allOrderedCount}/${group.totalLooksCount} LOOKS`;

    if (gIdx > 0) {
      doc.addPage();
    }
    drawCreamPdfPageHeader(doc, meta.title, meta.subtitle, bannerTag, bannerRightNote);

    y = 37;
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(...MUTED_RGB);
    doc.text(
      `GARDEROBE ${group.gr} (${group.completeness.toFixed(0)}%)  ·  ${group.allOrderedCount} ORDERED LOOKS (${group.apparelLooks.length} APPAREL · ${group.accessoriesOnlyLooks.length} ACCESSORIES ONLY)  ·  ${group.units.toLocaleString('it-IT')} PCS  ·  € ${Math.round(group.value).toLocaleString('it-IT')}`,
      14,
      y,
    );
    y += 5;

    const renderLookList = async (list: LookAnalysis[]) => {
      for (const look of list) {
        const lookImgSrc = look.lookPhoto || look.fotolook;
        const totalCards = (lookImgSrc ? 1 : 0) + look.items.length;
        const cardRows = Math.max(1, Math.ceil(totalCards / 6));
        const estimatedLookH =
          14.5 + cardRows * rowStepY + (look.missing.length > 0 ? 11 : 3);
        const spaceNeeded = estimatedLookH <= 246 ? estimatedLookH : 66;
        y = ensureCreamPdfSpace(
          doc,
          y,
          spaceNeeded,
          meta.title,
          meta.subtitle,
          bannerTag,
          bannerRightNote,
        );
        y = drawLookHeaderBlock(look, y);

        let x = 14;
        if (lookImgSrc) {
          const lookImg = await loadImageAsset(lookImgSrc);
          doc.setFillColor(...CARD_BG_RGB);
          doc.rect(x, y, cardW, cardH, 'F');

          if (!lookImg.placeholder) {
            const rect = fitContainRect(
              lookImg.width,
              lookImg.height,
              x + 0.6,
              y + 0.6,
              cardW - 1.2,
              cardH - 1.2,
            );
            try {
              doc.addImage(
                lookImg.dataUrl,
                lookImg.extension.toUpperCase(),
                rect.x,
                rect.y,
                rect.w,
                rect.h,
                lookImg.alias,
                'FAST',
              );
            } catch {
              // ignore unsupported image decode
            }
          }

          // Gold border around Look photo card
          doc.setDrawColor(...GOLD_RGB);
          doc.setLineWidth(0.35);
          doc.rect(x, y, cardW, cardH);

          // Top-left gold badge "LOOK X"
          const badgeText = `LOOK ${look.look}`;
          doc.setFont('helvetica', 'bold');
          doc.setFontSize(5.2);
          const badgeW = Math.min(cardW - 2, doc.getTextWidth(badgeText) + 3.2);
          doc.setFillColor(...GOLD_RGB);
          doc.rect(x, y, badgeW, 4, 'F');
          doc.setTextColor(251, 248, 241);
          doc.text(badgeText, x + 1.6, y + 2.75);

          // Captions under Look card
          doc.setFont('times', 'normal');
          doc.setFontSize(8);
          doc.setTextColor(...ESPRESSO_RGB);
          doc.text(`Look ${look.look}`, x, y + cardH + 3.8);
          doc.setFont('helvetica', 'normal');
          doc.setFontSize(5.8);
          doc.setTextColor(...MUTED_RGB);
          doc.text(`GR ${look.gr} · FOTOLOOK`, x, y + cardH + 7.2);

          x += stepX;
        }

        for (const item of look.items) {
          if (x + cardW > 196.5) {
            x = 14;
            y += rowStepY;
            y = ensureCreamPdfSpace(
              doc,
              y,
              rowStepY + 4,
              meta.title,
              meta.subtitle,
              bannerTag,
              bannerRightNote,
            );
          }

          doc.setFillColor(...CARD_BG_RGB);
          doc.rect(x, y, cardW, cardH, 'F');

          if (item.ref.photo) {
            const img = await loadImageAsset(item.ref.photo);
            if (!img.placeholder) {
              const rect = fitContainRect(
                img.width,
                img.height,
                x + 0.6,
                y + 0.6,
                cardW - 1.2,
                cardH - 1.2,
              );
              try {
                doc.addImage(
                  img.dataUrl,
                  img.extension.toUpperCase(),
                  rect.x,
                  rect.y,
                  rect.w,
                  rect.h,
                  img.alias,
                  'FAST',
                );
              } catch {
                // ignore unsupported image decode
              }
            }
          }

          // Card border (subtle for matched, red for missing)
          doc.setDrawColor(...(item.matched ? SOFT_BORDER_RGB : MISSING_RED_RGB));
          doc.setLineWidth(item.matched ? 0.25 : 0.35);
          doc.rect(x, y, cardW, cardH);

          // Top-left MATCHED / MISSING status badge
          const statusText = item.matched ? 'MATCHED' : 'MISSING';
          doc.setFont('helvetica', 'bold');
          doc.setFontSize(5.2);
          const statusW = doc.getTextWidth(statusText) + 3.2;
          doc.setFillColor(...(item.matched ? MATCHED_GREEN_RGB : MISSING_RED_RGB));
          doc.rect(x, y, statusW, 4, 'F');
          doc.setTextColor(251, 248, 241);
          doc.text(statusText, x + 1.6, y + 2.75);

          // Item label (MODEL - COLOR CODE) wrapped cleanly to card width
          const itemLabel = [item.ref.model, item.ref.colorCode].filter(Boolean).join(' - ');
          doc.setFont('times', 'normal');
          doc.setFontSize(7.4);
          doc.setTextColor(...ESPRESSO_RGB);
          const wrappedLines = (doc.splitTextToSize(itemLabel, cardW) as string[]).slice(0, 2);
          const lineBaseY = y + cardH + 3.8;
          wrappedLines.forEach((line, idx) => {
            doc.text(line, x, lineBaseY + idx * 3.1);
          });

          // Units & Euro value
          const metricY = lineBaseY + Math.max(1, wrappedLines.length) * 3.1 + 0.4;
          doc.setFont('helvetica', 'normal');
          doc.setFontSize(6.2);
          doc.setTextColor(...GOLD_RGB);
          doc.text(
            `${item.units} pcs · € ${Math.round(item.value).toLocaleString('it-IT')}`,
            x,
            metricY,
          );

          x += stepX;
        }

        y += rowStepY;

        if (look.missing.length > 0) {
          const missingText = `Missing to complete: ${look.missing
            .map((m) => [m.ref.model, m.ref.colorCode].filter(Boolean).join(' - '))
            .join(', ')}`;
          doc.setFont('helvetica', 'normal');
          doc.setFontSize(6.3);
          doc.setTextColor(...MUTED_RGB);
          const missingLines = (doc.splitTextToSize(missingText, 182) as string[]).slice(0, 2);
          y = ensureCreamPdfSpace(
            doc,
            y,
            missingLines.length * 3.2 + 3,
            meta.title,
            meta.subtitle,
            bannerTag,
            bannerRightNote,
          );
          missingLines.forEach((line, idx) => {
            doc.text(line, 14, y + idx * 3.2);
          });
          y += missingLines.length * 3.2 + 2;
        }

        y += 3;
      }
    };

    await renderLookList(group.apparelLooks);

    if (group.accessoriesOnlyLooks.length > 0) {
      const firstAcc = group.accessoriesOnlyLooks[0];
      const firstCards =
        (firstAcc.lookPhoto || firstAcc.fotolook ? 1 : 0) + firstAcc.items.length;
      const firstRows = Math.max(1, Math.ceil(firstCards / 6));
      const firstEstimated =
        14.5 + firstRows * rowStepY + (firstAcc.missing.length > 0 ? 11 : 3);
      y = ensureCreamPdfSpace(
        doc,
        y,
        12 + (firstEstimated <= 230 ? firstEstimated : 66),
        meta.title,
        meta.subtitle,
        bannerTag,
        bannerRightNote,
      );
      doc.setFillColor(...ESPRESSO_RGB);
      doc.rect(14, y, 182, 7.5, 'F');
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(8);
      doc.setTextColor(...CREAM_BG_RGB);
      doc.text(
        `ACCESSORIES ONLY · ORDERED LOOKS (${group.accessoriesOnlyLooks.length})`,
        17,
        y + 5,
      );
      y += 11;
      await renderLookList(group.accessoriesOnlyLooks);
    }
  }

  forceDownloadPdf(doc, filename);
  return {exportedCount: totalOrderedCount, filename};
}

export async function exportTablePdf(
  meta: {title: string; subtitle: string},
  columns: string[],
  rows: ReportTableRow[],
) {
  const doc = new jsPDF({unit: 'mm', format: 'a4', compress: true});
  drawPdfHeader(doc, meta.title, meta.subtitle);

  // 20% larger photo slot (12 -> 14.4 mm wide, ~1:1.08 aspect ratio) with zero distortion
  const boxW = 14.4;
  const boxH = 15.6;
  const rowStep = 19;
  const textStartX = 31.5;
  const colWidth = (196 - textStartX) / columns.length;
  const cellMaxW = Math.max(8, colWidth - 2.5);
  let y = 44;

  const drawTableHeader = () => {
    doc.setFontSize(columns.length >= 6 ? 7.2 : 8);
    doc.setTextColor(...GOLD_RGB);
    doc.text('IMAGE', 14, y);
    columns.forEach((col, idx) => {
      const colText = (doc.splitTextToSize(col.toUpperCase(), cellMaxW) as string[])[0] ?? '';
      doc.text(colText, textStartX + idx * colWidth, y);
    });
    doc.setDrawColor(...GOLD_RGB);
    doc.line(14, y + 2, 196, y + 2);
    y += 6;
    doc.setTextColor(...ESPRESSO_RGB);
  };

  drawTableHeader();

  for (const row of rows) {
    const needed = row.variant === 'separator' || row.variant === 'total' ? 14 : rowStep;
    if (y + needed > 285) {
      doc.addPage();
      drawPdfHeader(doc, meta.title, meta.subtitle);
      y = 44;
      drawTableHeader();
    }

    if (row.variant === 'separator') {
      doc.setDrawColor(...GOLD_RGB);
      doc.line(14, y + 1, 196, y + 1);
      doc.setFontSize(8);
      doc.setTextColor(...GOLD_RGB);
      doc.text(String(row.cells[0] ?? '').toUpperCase(), 105, y + 6, {
        align: 'center',
      });
      doc.line(14, y + 9, 196, y + 9);
      doc.setTextColor(...ESPRESSO_RGB);
      y += 13;
      continue;
    }

    if (row.variant === 'total') {
      doc.setDrawColor(...GOLD_RGB);
      doc.line(14, y + 1, 196, y + 1);
      doc.setFont('times', 'bold');
      doc.setFontSize(8.5);
      doc.setTextColor(...ESPRESSO_RGB);
      row.cells.forEach((cell, idx) => {
        const lines = (doc.splitTextToSize(String(cell), cellMaxW) as string[]).slice(0, 2);
        lines.forEach((line, lineIdx) =>
          doc.text(line, textStartX + idx * colWidth, y + 6 + lineIdx * 3.6),
        );
      });
      doc.setFont('times', 'normal');
      y += 13;
      continue;
    }

    const img = await loadImageAsset(row.image);
    const frameRect = fitContainRect(img.width, img.height, 14, y, boxW, boxH);
    if (!img.placeholder) {
      try {
          doc.addImage(
          img.dataUrl,
          img.extension.toUpperCase(),
          frameRect.x,
          frameRect.y,
          frameRect.w,
          frameRect.h,
          img.alias,
          'FAST',
        );
      } catch {
        // ignore unsupported image decode
      }
    }
    doc.setDrawColor(225, 216, 202);
    doc.rect(frameRect.x, frameRect.y, frameRect.w, frameRect.h);

    doc.setFontSize(columns.length >= 6 ? 7.5 : 8);
    doc.setTextColor(...ESPRESSO_RGB);
    row.cells.forEach((cell, idx) => {
      const wrapped = (doc.splitTextToSize(String(cell), cellMaxW) as string[]).slice(0, 2);
      const baseTextY =
        wrapped.length > 1 ? y + boxH / 2 - 0.8 : y + boxH / 2 + 1;
      wrapped.forEach((line, lineIdx) =>
        doc.text(line, textStartX + idx * colWidth, baseTextY + lineIdx * 3.5),
      );
    });
    y += rowStep;
  }

  const pdfFilename = `garderobe-${sanitizeFilenameSlug(meta.title)}.pdf`;
  forceDownloadPdf(doc, pdfFilename);
  return pdfFilename;
}

export async function exportSummaryPdf(
  analysis: CollectionAnalysis,
  meta: {title: string; subtitle: string},
  orderStats?: OrderStats | null,
) {
  const totalLooks = analysis.garderobes.reduce((s, gr) => s + gr.looks.length, 0);
  const totalCompleteLooks = analysis.garderobes.reduce(
    (s, gr) => s + gr.completeLooks,
    0,
  );
  const totalUnits = analysis.garderobes.reduce((s, gr) => s + gr.units, 0);
  const totalValue = analysis.garderobes.reduce((s, gr) => s + gr.value, 0);
  const overallCompleteness =
    totalLooks > 0 ? (totalCompleteLooks / totalLooks) * 100 : 0;

  const attachedUnits = orderStats?.fileUnits ?? analysis.units;
  const attachedValue = orderStats?.fileValue ?? analysis.value;
  const attachedFilesCount = orderStats?.sourceFiles?.length ?? 1;
  const scopeMatchesAttached =
    Math.abs(analysis.units - attachedUnits) < 0.001 &&
    Math.abs(analysis.value - attachedValue) < 0.01;

  const extraCheckRows: ReportTableRow[] = [
    {
      id: 'summary-scope-order',
      image: '',
      variant: 'total',
      cells: [
        'ORDER IN SCOPE (ALL ITEMS)',
        totalLooks,
        totalCompleteLooks,
        scopeMatchesAttached ? 'IDENTICAL' : 'SCOPE FILTERED',
        analysis.units,
        Math.round(analysis.value).toLocaleString('it-IT'),
      ],
    },
    ...(orderStats
      ? [
          {
            id: 'summary-attached-files',
            image: '',
            variant: 'total' as const,
            cells: [
              `ATTACHED FILES (${attachedFilesCount})`,
              orderStats.parsedRows,
              orderStats.fileRows,
              scopeMatchesAttached ? 'CHECK: IDENTICAL' : 'ATTACHED TOTAL',
              attachedUnits,
              Math.round(attachedValue).toLocaleString('it-IT'),
            ],
          },
        ]
      : []),
  ];

  const filename = await exportTablePdf(
    meta,
    ['Garderobe', 'Looks', 'Complete', 'Compl. %', 'Pcs', 'Value EUR'],
    [
      ...analysis.garderobes.map((gr) => ({
        id: `gr-${gr.gr}`,
        image:
          gr.looks.find((l) => l.fotolook)?.fotolook ??
          gr.looks.find((l) => l.lookPhoto)?.lookPhoto ??
          gr.looks.flatMap((l) => l.items).find((i) => i.ref.photo)?.ref.photo ??
          '',
        cells: [
          `GR ${gr.gr}`,
          gr.looks.length,
          gr.completeLooks,
          `${gr.completeness.toFixed(1)}%`,
          gr.units,
          Math.round(gr.value).toLocaleString('it-IT'),
        ],
      })),
      {
        id: 'summary-total',
        image: '',
        variant: 'total',
        cells: [
          `TOTAL (${analysis.garderobes.length} GR)`,
          totalLooks,
          totalCompleteLooks,
          `${overallCompleteness.toFixed(1)}%`,
          totalUnits,
          Math.round(totalValue).toLocaleString('it-IT'),
        ],
      },
      ...extraCheckRows,
    ],
  );

  return {
    filename,
    scopeUnits: analysis.units,
    scopeValue: analysis.value,
    attachedUnits,
    attachedValue,
    identical: scopeMatchesAttached,
  };
}

export function sanitizeFilenameSlug(name: string): string {
  const cleaned = name
    .toLowerCase()
    .replace(/[^a-z0-9._-]+/g, '-')
    .replace(/^-+|-+$/g, '');
  return cleaned || 'export';
}

export function sanitizeSheetName(name: string): string {
  const cleaned = name
    .replace(/[*?:\\/[\]]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 31);
  return cleaned || 'Report';
}

const workbookImageIdCache = new WeakMap<
  ExcelJS.Workbook,
  Map<string, number>
>();

async function embedWorkbookImage(
  wb: ExcelJS.Workbook,
  ws: ExcelJS.Worksheet,
  rowIndex: number,
  src: string,
) {
  if (!src) return;
  try {
    let urlToId = workbookImageIdCache.get(wb);
    if (!urlToId) {
      urlToId = new Map<string, number>();
      workbookImageIdCache.set(wb, urlToId);
    }
    let imageId = urlToId.get(src);
    if (imageId === undefined) {
      const img = await loadImageAsset(src);
      if (img.placeholder) return;
      imageId = wb.addImage({
        buffer: img.buffer,
        extension: img.extension,
      });
      urlToId.set(src, imageId);
    }
    ws.addImage(imageId, {
      tl: {col: 0.15, row: rowIndex - 1 + 0.1},
      ext: {width: 50, height: 50},
    });
  } catch {
    // skip unsupported or malformed embedded image without aborting export
  }
}

function styleWorkbookHeader(ws: ExcelJS.Worksheet) {
  const row = ws.getRow(1);
  row.font = {
    bold: true,
    color: {argb: 'FFF5EEE2'},
    name: 'Montserrat',
    size: 10,
  };
  row.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: {argb: 'FF2B2018'},
  };
  row.alignment = {vertical: 'middle'};
  row.height = 22;
}

async function downloadWorkbook(wb: ExcelJS.Workbook, filename: string) {
  const buf = await wb.xlsx.writeBuffer();
  if (typeof document === 'undefined' || typeof URL === 'undefined') return;
  const blob = new Blob([buf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  a.rel = 'noopener';
  a.style.display = 'none';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}

export async function exportGarderobeExcel(
  looks: LookAnalysis[],
  filename: string,
) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Looks');
  ws.columns = [
    {header: 'Photo', key: 'photo', width: 14},
    {header: 'Look', key: 'look', width: 10},
    {header: 'Garderobe', key: 'gr', width: 12},
    {header: 'Model', key: 'model', width: 24},
    {header: 'Type', key: 'type', width: 16},
    {header: 'Macro Analisi', key: 'macroAnalisi', width: 14},
    {header: 'Color', key: 'color', width: 14},
    {header: 'Status', key: 'status', width: 12},
    {header: 'Units', key: 'units', width: 10},
    {header: 'Value', key: 'value', width: 16},
  ];
  styleWorkbookHeader(ws);

  const urlsToPreload = new Set<string>();
  for (const look of looks) {
    const lookImgSrc = look.fotolook || look.lookPhoto;
    if (lookImgSrc) urlsToPreload.add(lookImgSrc);
    for (const item of look.items) {
      if (item.ref.photo) urlsToPreload.add(item.ref.photo);
    }
  }
  await preloadImageAssets([...urlsToPreload], 12);

  let rowIndex = 2;
  for (const look of looks) {
    const lookImgSrc = look.fotolook || look.lookPhoto;
    if (lookImgSrc) {
      const lookRow = ws.getRow(rowIndex);
      lookRow.height = 60;
      lookRow.getCell('look').value = look.look;
      lookRow.getCell('gr').value = look.gr;
      lookRow.getCell('model').value = `LOOK ${look.look}`;
      lookRow.getCell('type').value = 'Fotolook';
      lookRow.getCell('macroAnalisi').value = '';
      lookRow.getCell('color').value = '';
      lookRow.getCell('status').value = 'LOOK';
      lookRow.getCell('status').font = {color: {argb: 'FF9E7C38'}, bold: true};
      lookRow.getCell('units').value = look.units;
      lookRow.getCell('value').value = look.value;
      lookRow.getCell('value').numFmt = '#,##0.00 "€"';
      lookRow.alignment = {vertical: 'middle'};
      await embedWorkbookImage(wb, ws, rowIndex, lookImgSrc);
      rowIndex++;
    }
    for (const item of look.items) {
      const row = ws.getRow(rowIndex);
      row.height = 60;
      row.getCell('look').value = look.look;
      row.getCell('gr').value = look.gr;
      row.getCell('model').value = item.ref.model;
      row.getCell('type').value = item.ref.specifica;
      row.getCell('macroAnalisi').value = item.ref.macroAnalisi ?? '';
      row.getCell('color').value = item.ref.colorCode;
      row.getCell('status').value = item.matched ? 'MATCHED' : 'MISSING';
      row.getCell('status').font = {
        color: {argb: item.matched ? 'FF1F6B3B' : 'FFA33636'},
        bold: true,
      };
      row.getCell('units').value = item.units;
      row.getCell('value').value = item.value;
      row.getCell('value').numFmt = '#,##0.00 "€"';
      row.alignment = {vertical: 'middle'};
      await embedWorkbookImage(wb, ws, rowIndex, item.ref.photo);
      rowIndex++;
    }
  }

  const totalRow = ws.getRow(rowIndex);
  totalRow.height = 24;
  totalRow.getCell('model').value = `TOTAL (${looks.length} looks)`;
  totalRow.getCell('units').value = looks.reduce((s, l) => s + l.units, 0);
  totalRow.getCell('value').value = looks.reduce((s, l) => s + l.value, 0);
  totalRow.getCell('value').numFmt = '#,##0.00 "€"';
  totalRow.font = {bold: true, color: {argb: 'FF2B2018'}, size: 10};
  totalRow.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: {argb: 'FFEDE3D2'},
  };
  totalRow.alignment = {vertical: 'middle'};

  await downloadWorkbook(wb, filename);
}

export async function exportTableExcel(
  sheetName: string,
  columns: string[],
  rows: ReportTableRow[],
  filename: string,
) {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet(sanitizeSheetName(sheetName));
  ws.columns = [
    {header: 'IMAGE', key: 'image', width: 10},
    ...columns.map((col, idx) => ({header: col, key: `c${idx}`, width: 22})),
  ];
  styleWorkbookHeader(ws);

  const tableUrls = new Set<string>();
  for (const r of rows) {
    if (r.image) tableUrls.add(r.image);
  }
  await preloadImageAssets([...tableUrls], 12);

  let rowIndex = 2;
  for (const r of rows) {
    const row = ws.getRow(rowIndex);
    row.alignment = {vertical: 'middle'};

    if (r.variant === 'separator') {
      row.height = 20;
      row.getCell(1).value = String(r.cells[0] ?? '');
      row.font = {bold: true, color: {argb: 'FF9E7C38'}, size: 10};
      row.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: {argb: 'FFF5EEE2'},
      };
      ws.mergeCells(rowIndex, 1, rowIndex, columns.length + 1);
      row.alignment = {vertical: 'middle', horizontal: 'center'};
      row.commit();
      rowIndex++;
      continue;
    }

    if (r.variant === 'total') {
      row.height = 22;
      r.cells.forEach((cell, idx) => {
        row.getCell(`c${idx}`).value = cell;
      });
      row.font = {bold: true, color: {argb: 'FF2B2018'}, size: 10};
      row.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: {argb: 'FFEDE3D2'},
      };
      row.commit();
      rowIndex++;
      continue;
    }

    row.height = 52;
    r.cells.forEach((cell, idx) => {
      row.getCell(`c${idx}`).value = cell;
    });
    row.commit();
    await embedWorkbookImage(wb, ws, rowIndex, r.image);
    rowIndex++;
  }

  await downloadWorkbook(wb, filename);
}

export async function exportFullExcel(
  analysis: CollectionAnalysis,
  orders: OrderRow[],
  filename: string,
  refRows?: RefRow[],
  orderStats?: OrderStats | null,
) {
  const wb = new ExcelJS.Workbook();
  const getLookPhoto = (look: LookAnalysis) =>
    look.fotolook ||
    look.lookPhoto ||
    look.items.find((i) => i.ref.photo)?.ref.photo ||
    '';

  const fullExcelUrls = new Set<string>();
  for (const gr of analysis.garderobes) {
    const u = gr.looks.map(getLookPhoto).find(Boolean);
    if (u) fullExcelUrls.add(u);
  }
  for (const look of analysis.looks) {
    const u = getLookPhoto(look);
    if (u) fullExcelUrls.add(u);
  }
  for (const ord of orders) {
    if (ord.image) fullExcelUrls.add(ord.image);
  }
  await preloadImageAssets([...fullExcelUrls], 12);

  const grSheet = wb.addWorksheet('Garderobes');
  grSheet.columns = [
    {header: 'IMAGE', key: 'image', width: 10},
    {header: 'Garderobe', key: 'gr', width: 14},
    {header: 'Looks', key: 'looks', width: 10},
    {header: 'Complete', key: 'complete', width: 12},
    {header: 'Completeness %', key: 'pct', width: 18},
    {header: 'Units', key: 'units', width: 12},
    {header: 'Value', key: 'value', width: 18},
  ];
  styleWorkbookHeader(grSheet);

  let grRowIdx = 2;
  for (const gr of analysis.garderobes) {
    const row = grSheet.getRow(grRowIdx);
    row.height = 52;
    row.alignment = {vertical: 'middle'};
    row.getCell('gr').value = `GR ${gr.gr}`;
    row.getCell('looks').value = gr.looks.length;
    row.getCell('complete').value = gr.completeLooks;
    row.getCell('pct').value = Number(gr.completeness.toFixed(1));
    row.getCell('units').value = gr.units;
    row.getCell('value').value = gr.value;
    await embedWorkbookImage(
      wb,
      grSheet,
      grRowIdx,
      gr.looks.map(getLookPhoto).find(Boolean) ?? '',
    );
    grRowIdx++;
  }
  const totalGrLooks = analysis.garderobes.reduce((s, g) => s + g.looks.length, 0);
  const totalGrComplete = analysis.garderobes.reduce((s, g) => s + g.completeLooks, 0);
  const grTotalRow = grSheet.getRow(grRowIdx);
  grTotalRow.height = 24;
  grTotalRow.alignment = {vertical: 'middle'};
  grTotalRow.getCell('gr').value = `TOTAL (${analysis.garderobes.length} GR)`;
  grTotalRow.getCell('looks').value = totalGrLooks;
  grTotalRow.getCell('complete').value = totalGrComplete;
  grTotalRow.getCell('pct').value =
    totalGrLooks > 0 ? Number(((totalGrComplete / totalGrLooks) * 100).toFixed(1)) : 0;
  grTotalRow.getCell('units').value = analysis.garderobes.reduce((s, g) => s + g.units, 0);
  grTotalRow.getCell('value').value = analysis.garderobes.reduce((s, g) => s + g.value, 0);
  grTotalRow.font = {bold: true, color: {argb: 'FF2B2018'}, size: 10};
  grTotalRow.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: {argb: 'FFEDE3D2'},
  };
  grSheet.getColumn(7).numFmt = '#,##0.00 "€"';

  const lookSheet = wb.addWorksheet('Looks');
  lookSheet.columns = [
    {header: 'IMAGE', key: 'image', width: 10},
    {header: 'Look', key: 'look', width: 12},
    {header: 'Garderobe', key: 'gr', width: 12},
    {header: 'Completeness %', key: 'pct', width: 18},
    {header: 'Missing', key: 'missing', width: 40},
    {header: 'Units', key: 'units', width: 12},
    {header: 'Value', key: 'value', width: 18},
  ];
  styleWorkbookHeader(lookSheet);

  let lookRowIdx = 2;
  for (const look of analysis.looks) {
    const row = lookSheet.getRow(lookRowIdx);
    row.height = 52;
    row.alignment = {vertical: 'middle'};
    row.getCell('look').value = look.look;
    row.getCell('gr').value = look.gr;
    row.getCell('pct').value = Number(look.completeness.toFixed(1));
    row.getCell('missing').value = look.missing
      .map((m) => m.ref.model)
      .join(', ');
    row.getCell('units').value = look.units;
    row.getCell('value').value = look.value;
    await embedWorkbookImage(wb, lookSheet, lookRowIdx, getLookPhoto(look));
    lookRowIdx++;
  }
  const lookTotalRow = lookSheet.getRow(lookRowIdx);
  lookTotalRow.height = 24;
  lookTotalRow.alignment = {vertical: 'middle'};
  lookTotalRow.getCell('look').value = `TOTAL (${analysis.looks.length})`;
  lookTotalRow.getCell('pct').value =
    analysis.looks.length > 0
      ? Number(
          (
            analysis.looks.reduce((s, l) => s + l.completeness, 0) /
            analysis.looks.length
          ).toFixed(1),
        )
      : 0;
  lookTotalRow.getCell('units').value = analysis.looks.reduce((s, l) => s + l.units, 0);
  lookTotalRow.getCell('value').value = analysis.looks.reduce((s, l) => s + l.value, 0);
  lookTotalRow.font = {bold: true, color: {argb: 'FF2B2018'}, size: 10};
  lookTotalRow.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: {argb: 'FFEDE3D2'},
  };
  lookSheet.getColumn(7).numFmt = '#,##0.00 "€"';

  const orderSheet = wb.addWorksheet('Order rows');
  orderSheet.columns = [
    {header: 'IMAGE', key: 'image', width: 10},
    {header: 'Style', key: 'styleName', width: 22},
    {header: 'Style #', key: 'styleNumber', width: 14},
    {header: 'Color', key: 'colorName', width: 16},
    {header: 'Retailer', key: 'retailer', width: 30},
    {header: 'Country', key: 'country', width: 16},
    {header: 'Category', key: 'category', width: 16},
    {header: 'Macro Analisi', key: 'macroAnalisi', width: 15},
    {header: 'Sottogruppo', key: 'sottogruppo', width: 16},
    {header: 'Units', key: 'units', width: 10},
    {header: 'Value', key: 'value', width: 16},
  ];
  styleWorkbookHeader(orderSheet);

  let ordRowIdx = 2;
  for (const ord of orders) {
    const row = orderSheet.getRow(ordRowIdx);
    row.height = 52;
    row.alignment = {vertical: 'middle'};
    row.getCell('styleName').value = ord.styleName;
    row.getCell('styleNumber').value = ord.styleNumber;
    row.getCell('colorName').value = ord.colorName;
    row.getCell('retailer').value = ord.retailer;
    row.getCell('country').value = ord.country;
    row.getCell('category').value = ord.category;
    row.getCell('macroAnalisi').value = ord.macroAnalisi ?? '—';
    row.getCell('sottogruppo').value = ord.sottogruppo ?? '—';
    row.getCell('units').value = ord.units;
    row.getCell('value').value = ord.value;
    await embedWorkbookImage(wb, orderSheet, ordRowIdx, ord.image);
    ordRowIdx++;
  }
  const orderUnits = orders.reduce((s, o) => s + o.units, 0);
  const orderValue = orders.reduce((s, o) => s + o.value, 0);
  const ordTotalRow = orderSheet.getRow(ordRowIdx);
  ordTotalRow.height = 24;
  ordTotalRow.alignment = {vertical: 'middle'};
  ordTotalRow.getCell('styleName').value = `TOTAL (${orders.length} rows)`;
  ordTotalRow.getCell('units').value = orderUnits;
  ordTotalRow.getCell('value').value = orderValue;
  ordTotalRow.font = {bold: true, color: {argb: 'FF2B2018'}, size: 10};
  ordTotalRow.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: {argb: 'FFEDE3D2'},
  };
  orderSheet.getColumn(11).numFmt = '#,##0.00 "€"';

  const checkSheet = wb.addWorksheet('Check Totali');
  checkSheet.columns = [
    {header: 'Origine / Sezione', key: 'label', width: 38},
    {header: 'Righe', key: 'rows', width: 12},
    {header: 'Pezzi', key: 'units', width: 14},
    {header: 'Importo (€)', key: 'value', width: 18},
    {header: 'Totale Dichiarato File', key: 'declared', width: 26},
    {header: 'Esito Verifica', key: 'status', width: 28},
  ];
  styleWorkbookHeader(checkSheet);

  const attachedUnits = orderStats?.fileUnits ?? orderUnits;
  const attachedValue = orderStats?.fileValue ?? orderValue;
  const unitsDelta = orderUnits - attachedUnits;
  const valueDelta = orderValue - attachedValue;
  const identical =
    Math.abs(unitsDelta) < 0.001 &&
    Math.abs(valueDelta) < 0.01 &&
    (orderStats?.sourceFiles ?? []).every((sf) => sf.declaredMatch !== false);

  let chkIdx = 2;
  for (const sf of orderStats?.sourceFiles ?? []) {
    const r = checkSheet.getRow(chkIdx++);
    r.getCell('label').value = sf.fileName;
    r.getCell('rows').value = sf.parsedRows;
    r.getCell('units').value = sf.units;
    r.getCell('value').value = sf.value;
    r.getCell('declared').value =
      sf.declaredUnits !== null && sf.declaredUnits !== undefined
        ? `${sf.declaredUnits} pz${sf.declaredValue !== null && sf.declaredValue !== undefined ? ` / € ${sf.declaredValue.toLocaleString('it-IT', {minimumFractionDigits: Math.abs(sf.declaredValue - Math.round(sf.declaredValue)) > 0.004 ? 2 : 0, maximumFractionDigits: 2})}` : ''}`
        : sf.declaredValue !== null && sf.declaredValue !== undefined
          ? `€ ${sf.declaredValue.toLocaleString('it-IT', {minimumFractionDigits: Math.abs(sf.declaredValue - Math.round(sf.declaredValue)) > 0.004 ? 2 : 0, maximumFractionDigits: 2})}`
          : '—';
    r.getCell('status').value =
      sf.declaredMatch === false
        ? 'ATTENZIONE: totale file diverso dalle righe'
        : sf.declaredMatch === true
          ? 'OK · Coerente con riga Totale'
          : 'OK · Somma righe';
  }

  const chkAttachedRow = checkSheet.getRow(chkIdx++);
  chkAttachedRow.height = 22;
  chkAttachedRow.getCell('label').value = `TOTALE FILE ALLEGATI (${orderStats?.sourceFiles?.length ?? 1})`;
  chkAttachedRow.getCell('rows').value = orderStats?.parsedRows ?? orders.length;
  chkAttachedRow.getCell('units').value = attachedUnits;
  chkAttachedRow.getCell('value').value = attachedValue;
  chkAttachedRow.getCell('declared').value = 'Base di riferimento';
  chkAttachedRow.getCell('status').value = 'FILE ALLEGATI';
  chkAttachedRow.font = {bold: true, color: {argb: 'FF1B2A4A'}, size: 10};
  chkAttachedRow.fill = {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFEDE3D2'}};

  const chkExportRow = checkSheet.getRow(chkIdx++);
  chkExportRow.height = 22;
  chkExportRow.getCell('label').value = 'TOTALE ORDER ROWS (EXCEL SCARICATO)';
  chkExportRow.getCell('rows').value = orders.length;
  chkExportRow.getCell('units').value = orderUnits;
  chkExportRow.getCell('value').value = orderValue;
  chkExportRow.getCell('declared').value = `Delta: ${unitsDelta >= 0 ? '+' : ''}${unitsDelta} pz · € ${valueDelta.toFixed(2)}`;
  chkExportRow.getCell('status').value = identical ? 'IDENTICO · 0 SCOSTAMENTI' : 'SCOSTAMENTO / FILTRO ATTIVO';
  chkExportRow.font = {
    bold: true,
    color: {argb: identical ? 'FF15803D' : 'FFB91C1C'},
    size: 10,
  };
  chkExportRow.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: {argb: identical ? 'FFEFF9F3' : 'FFFEF2F2'},
  };
  checkSheet.getColumn(4).numFmt = '#,##0.00 "€"';

  if (refRows && refRows.length > 0) {
    const refSheet = wb.addWorksheet('Database');
    refSheet.columns = [
      {header: 'GR', key: 'gr', width: 10},
      {header: 'Look', key: 'look', width: 10},
      {header: 'Style #', key: 'styleNumber', width: 14},
      {header: 'Modello', key: 'model', width: 24},
      {header: 'Specifica', key: 'specifica', width: 16},
      {header: 'Macro Analisi', key: 'macroAnalisi', width: 15},
      {header: 'Sottogruppo', key: 'sottogruppo', width: 16},
      {header: 'Colore', key: 'colorCode', width: 20},
      {header: 'Key', key: 'key', width: 22},
    ];
    styleWorkbookHeader(refSheet);
    let rIdx = 2;
    for (const ref of refRows) {
      const row = refSheet.getRow(rIdx);
      row.getCell('gr').value = ref.gr;
      row.getCell('look').value = ref.look;
      row.getCell('styleNumber').value = ref.styleNumber;
      row.getCell('model').value = ref.model;
      row.getCell('specifica').value = ref.specifica;
      row.getCell('macroAnalisi').value = ref.macroAnalisi ?? '—';
      row.getCell('sottogruppo').value = ref.sottogruppo ?? '—';
      row.getCell('colorCode').value = ref.colorCode;
      row.getCell('key').value = ref.key;
      rIdx++;
    }
  }

  await downloadWorkbook(wb, filename);
  return {
    filename,
    orderUnits,
    orderValue,
    attachedUnits,
    attachedValue,
    identical,
  };
}

const NAVY_RGB: [number, number, number] = [27, 42, 74];
const CAMEL_RGB: [number, number, number] = [182, 141, 76];
const SAGE_RGB: [number, number, number] = [62, 107, 72];

function hexToRgb(
  hex: string,
  fallback: [number, number, number] = CAMEL_RGB,
): [number, number, number] {
  const clean = String(hex ?? '').trim().replace(/^#/, '');
  if (clean.length === 3) {
    const r = Number.parseInt(clean[0] + clean[0], 16);
    const g = Number.parseInt(clean[1] + clean[1], 16);
    const b = Number.parseInt(clean[2] + clean[2], 16);
    if (!Number.isNaN(r) && !Number.isNaN(g) && !Number.isNaN(b)) {
      return [r, g, b];
    }
  } else if (clean.length === 6) {
    const r = Number.parseInt(clean.slice(0, 2), 16);
    const g = Number.parseInt(clean.slice(2, 4), 16);
    const b = Number.parseInt(clean.slice(4, 6), 16);
    if (!Number.isNaN(r) && !Number.isNaN(g) && !Number.isNaN(b)) {
      return [r, g, b];
    }
  }
  return fallback;
}

function tintRgb(
  rgb: [number, number, number],
  whiteRatio = 0.42,
): [number, number, number] {
  return [
    Math.round(rgb[0] + (255 - rgb[0]) * whiteRatio),
    Math.round(rgb[1] + (255 - rgb[1]) * whiteRatio),
    Math.round(rgb[2] + (255 - rgb[2]) * whiteRatio),
  ];
}

function drawPdfDonutSector(
  doc: jsPDF,
  cx: number,
  cy: number,
  rInner: number,
  rOuter: number,
  startDeg: number,
  endDeg: number,
  rgb: [number, number, number],
) {
  const span = endDeg - startDeg;
  if (span <= 0.2) return;
  const steps = Math.max(4, Math.ceil(span / 4));
  doc.setFillColor(...rgb);
  for (let i = 0; i < steps; i++) {
    const a1 = ((startDeg + (span * i) / steps) * Math.PI) / 180;
    const a2 = ((startDeg + (span * (i + 1)) / steps + 0.18) * Math.PI) / 180;
    const x1o = cx + rOuter * Math.cos(a1);
    const y1o = cy + rOuter * Math.sin(a1);
    const x2o = cx + rOuter * Math.cos(a2);
    const y2o = cy + rOuter * Math.sin(a2);
    const x1i = cx + rInner * Math.cos(a1);
    const y1i = cy + rInner * Math.sin(a1);
    const x2i = cx + rInner * Math.cos(a2);
    const y2i = cy + rInner * Math.sin(a2);
    doc.triangle(x1o, y1o, x2o, y2o, x2i, y2i, 'F');
    doc.triangle(x1o, y1o, x2i, y2i, x1i, y1i, 'F');
  }
}

const PM_TAB_TITLES: Record<
  PmActiveTabId,
  {it: string; en: string; slug: string}
> = {
  sizes: {
    it: 'A. Curva Taglie — Stampa Vista Attiva',
    en: 'A. Size Curve — Active View Printout',
    slug: 'curva-taglie',
  },
  topBottom: {
    it: 'B. Rapporto Top / Bottom (SKU) — Stampa Analisi',
    en: 'B. Top / Bottom Ratio (SKU) — Analysis Printout',
    slug: 'rapporto-top-bottom',
  },
  colors: {
    it: 'C. Matrice Colore (Macro-Blocchi & SKU)',
    en: 'C. Color Matrix (Macro-Blocks & SKUs)',
    slug: 'matrice-colore',
  },
  depth: {
    it: 'D. Profondita vs. Ampiezza & Broken Sizes',
    en: 'D. Depth vs. Width & Broken Sizes',
    slug: 'profondita-ampiezza',
  },
  audit: {
    it: 'E. Audit Ordine vs. Storico (1/12)',
    en: 'E. Order Audit vs. Historical (1/12)',
    slug: 'audit-storico',
  },
};

export type PmActiveTabId = 'sizes' | 'topBottom' | 'colors' | 'depth' | 'audit';

export interface ExportPmActiveTabParams {
  activeTab: PmActiveTabId;
  marketLabel: string;
  lang?: PmLang;
  sellOutFileName?: string | null;
  sizeAnalysis: SizeCurveAnalysis;
  selectedSpecLabel?: string;
  idealConfig?: IdealCurveConfig;
  topBottomAnalysis: TopBottomRatioAnalysis;
  filteredTopBottomSkus?: TopBottomSkuItem[];
  tbMacroFilter?: string;
  tbSkuSearch?: string;
  colorAnalysis: ColorMatrixAnalysis;
  colorViewMode?: 'blocks' | 'codes';
  colorClassFilter?: string;
  colorSearch?: string;
  clusterChartMetric?: 'value' | 'units';
  clusterChartColorMode?: 'cluster' | 'variant';
  selectedColorCluster?: string;
  depthAnalysis: DepthAssortmentAnalysis;
  filteredDepthSkus?: DepthAssortmentAnalysis['skus'];
  whatIf: WhatIfSimulationResult;
  cutPercent: number;
  skuRiskFilter?: string;
  skuSearch?: string;
  auditAnalysis?: AuditAnalysisResult;
  filteredAuditRows?: AuditRowResult[];
  auditFilterSummary?: string;
  benchmarkFileName?: string;
}

function pdfSafe(input: string): string {
  return String(input ?? '')
    .replace(/€/g, 'EUR')
    .replace(/⌈/g, '[')
    .replace(/⌉/g, ']')
    .replace(/×/g, 'x')
    .replace(/−/g, '-')
    .replace(/—|–/g, '-')
    .replace(/≥/g, '>=')
    .replace(/≤/g, '<=')
    .replace(/→/g, '->')
    .replace(/…/g, '...')
    .replace(/[’‘]/g, "'")
    .replace(/[“”]/g, '"');
}

function drawPmActiveTabHeader(
  doc: jsPDF,
  sectionHeading: string,
  marketLabel: string,
  pdfLang: 'it' | 'en',
) {
  doc.setFillColor(...NAVY_RGB);
  doc.rect(0, 0, 210, 28, 'F');
  doc.setTextColor(251, 249, 245);
  doc.setFont('times', 'normal');
  doc.setFontSize(18);
  doc.text(pdfSafe(sectionHeading), 14, 13.5);
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8.2);
  doc.setTextColor(...CAMEL_RGB);
  doc.text(
    pdfSafe(
      pdfLang === 'en'
        ? `PRODUCT MANAGER FW27  ·  SCOPE: ${marketLabel.toUpperCase()}`
        : `PRODUCT MANAGER FW27  ·  PERIMETRO: ${marketLabel.toUpperCase()}`,
    ),
    14,
    21.5,
  );
  doc.setTextColor(215, 208, 196);
  doc.text(
    new Date().toLocaleDateString(pdfLang === 'en' ? 'en-GB' : 'it-IT'),
    196,
    21.5,
    {align: 'right'},
  );
  doc.setTextColor(...ESPRESSO_RGB);
}

function ensurePmActiveSpace(
  doc: jsPDF,
  y: number,
  needed: number,
  sectionHeading: string,
  marketLabel: string,
  pdfLang: 'it' | 'en',
): number {
  if (y + needed > 282) {
    doc.addPage();
    drawPmActiveTabHeader(doc, sectionHeading, marketLabel, pdfLang);
    return 37;
  }
  return y;
}

async function renderTopBottomGarderobeBlocks(opts: {
  doc: jsPDF;
  y: number;
  blocks: TopBottomOrderedGarderobeBlock[];
  priorityMacro: 'BOTTOM' | 'TOP' | 'BALANCED';
  pdfLang: 'it' | 'en';
  checkSpace: (currY: number, needed: number) => number;
  fonts?: {sans: string; serif: string; isUnicode?: boolean};
  sectionTitle?: string;
}): Promise<number> {
  const {doc, blocks, priorityMacro, pdfLang, checkSpace} = opts;
  const sans = opts.fonts?.sans ?? 'helvetica';
  const serif = opts.fonts?.serif ?? 'times';
  const isUnicode = Boolean(opts.fonts?.isUnicode);
  const txt = (s: string) => (isUnicode ? String(s ?? '') : pdfSafe(s));

  let y = opts.y;
  if (blocks.length === 0) return y;

  // Preload all look figurini, look item photos, and proposal garment images
  const urlsToLoad = new Set<string>();
  for (const blk of blocks) {
    for (const lk of blk.orderedLooks) {
      if (lk.fotolook) urlsToLoad.add(lk.fotolook);
      for (const it of lk.items) {
        if (it.photo) urlsToLoad.add(it.photo);
      }
    }
    for (const prop of blk.proposals) {
      if (prop.image) urlsToLoad.add(prop.image);
    }
  }
  await preloadImageAssets([...urlsToLoad], 12);

  const drawFrameBox = (topY: number, bottomY: number) => {
    if (bottomY > topY + 2) {
      doc.setDrawColor(...NAVY_RGB);
      doc.setLineWidth(0.38);
      doc.rect(14, topY, 182, bottomY - topY, 'S');
    }
  };

  const drawContinuationHeader = (
    gr: string,
    completeness: number,
    orderedLooksCount: number,
    totalLooks: number,
    suffix: string,
  ) => {
    doc.setFillColor(...NAVY_RGB);
    doc.rect(14, y, 182, 7.2, 'F');
    doc.setFont(serif, 'bold');
    doc.setFontSize(8.5);
    doc.setTextColor(251, 249, 245);
    doc.text(txt(`GARDEROBE ${gr} (${suffix})`), 17, y + 4.9);

    doc.setFont(sans, 'normal');
    doc.setFontSize(6.8);
    doc.setTextColor(232, 221, 208);
    doc.text(
      txt(`${completeness.toFixed(0)}% · ${orderedLooksCount}/${totalLooks} Look`),
      193,
      y + 4.8,
      {align: 'right'},
    );
    y += 10.5;
  };

  // Section header matching reference PDF
  y = checkSpace(y, 76);
  doc.setFont(serif, 'bold');
  doc.setFontSize(12);
  doc.setTextColor(...NAVY_RGB);
  const headingText =
    opts.sectionTitle ??
    (pdfLang === 'en'
      ? `Ordered Looks & Garderobe Proposals (${blocks.length} Garderobes · Most to Least Complete)`
      : `Figurini Ordinati e Proposte per Garderobe (${blocks.length} Garderobe · Dal più completo al meno completo)`);
  doc.text(txt(headingText), 14, y);
  doc.setDrawColor(...CAMEL_RGB);
  doc.setLineWidth(0.35);
  doc.line(14, y + 1.8, 196, y + 1.8);
  y += 6.2;

  // Inner layout geometry inside 14..196 framed card (inner x: 17..193 = 176mm)
  const cardW = 26.5;
  const cardH = 33.5;
  const stepX = 29.8; // 17 + 5*29.8 + 26.5 = 192.5 <= 193
  const rowStepY = 47.5;

  const propW = 86.5;
  const propGapX = 3; // 17 + 86.5 + 3 + 86.5 = 193
  const propH = 23;
  const propRowStepY = 25.5;

  for (const blk of blocks) {
    const firstLook = blk.orderedLooks[0];
    const firstCards = firstLook
      ? (firstLook.fotolook ? 1 : 0) + firstLook.items.length
      : 0;
    const firstRows = Math.max(1, Math.ceil(firstCards / 6));
    const minFirstLookRowH = 9.5 + 5 + 10.5 + rowStepY;
    const minBlockStartH = firstLook
      ? Math.min(220, Math.max(minFirstLookRowH, 16 + firstRows * rowStepY))
      : 28;
    y = checkSpace(y, minBlockStartH);
    let frameStartY = y;

    const ensureBlockSpace = (needed: number, contSuffix: string): boolean => {
      if (y + needed > 278) {
        drawFrameBox(frameStartY, Math.min(281, y + 1.5));
        y = checkSpace(285, needed);
        frameStartY = y;
        drawContinuationHeader(
          blk.gr,
          blk.completeness,
          blk.orderedLooksCount,
          blk.totalLooks,
          contSuffix,
        );
        return true;
      }
      return false;
    };

    // Navy Garderobe Block Header Banner
    doc.setFillColor(...NAVY_RGB);
    doc.rect(14, y, 182, 9.5, 'F');
    doc.setFont(serif, 'bold');
    doc.setFontSize(10.5);
    doc.setTextColor(251, 249, 245);
    doc.text(txt(`GARDEROBE ${blk.gr}`), 17, y + 6.4);

    doc.setFont(sans, 'bold');
    doc.setFontSize(6.7);
    doc.setTextColor(232, 221, 208);
    const metaBannerText =
      pdfLang === 'en'
        ? `${blk.completeness.toFixed(0)}% COMPLETENESS  |  ${blk.orderedLooksCount}/${blk.totalLooks} ORDERED LOOKS  |  ${blk.units.toLocaleString('en-US')} PCS  |  EUR ${Math.round(blk.value).toLocaleString('en-US')}`
        : `${blk.completeness.toFixed(0)}% COMPLETEZZA  |  ${blk.orderedLooksCount}/${blk.totalLooks} LOOK ORDINATI  |  ${blk.units.toLocaleString('it-IT')} PZ  |  EUR ${Math.round(blk.value).toLocaleString('it-IT')}`;
    doc.text(txt(metaBannerText), 193, y + 6.1, {align: 'right'});

    y += 13.5;

    // Subheading line inside framed block
    doc.setFont(sans, 'bold');
    doc.setFontSize(6.8);
    doc.setTextColor(...GOLD_RGB);
    const subTitle =
      pdfLang === 'en'
        ? `ORDERED LOOKS - GARDEROBE ${blk.gr} (${blk.orderedLooks.length}) · MOST TO LEAST COMPLETE`
        : `FIGURINI ORDINATI - GARDEROBE ${blk.gr} (${blk.orderedLooks.length}) · DAL PIÙ COMPLETO AL MENO COMPLETO`;
    doc.text(txt(subTitle), 17, y);
    y += 4.2;

    // 1. All Looks of this Garderobe
    for (let lkIdx = 0; lkIdx < blk.orderedLooks.length; lkIdx++) {
      const lk = blk.orderedLooks[lkIdx];
      const totalCards = (lk.fotolook ? 1 : 0) + lk.items.length;
      const cardRows = Math.max(1, Math.ceil(totalCards / 6));
      const estimatedLookH =
        11 + cardRows * rowStepY + (lk.missingLabels.length > 0 ? 7 : 2);
      const spaceNeeded = estimatedLookH <= 230 ? estimatedLookH : 62;

      if (lkIdx > 0) {
        ensureBlockSpace(spaceNeeded, pdfLang === 'en' ? 'cont.' : 'continua');
      }

      if (lkIdx > 0) {
        doc.setDrawColor(...SOFT_BORDER_RGB);
        doc.setLineWidth(0.25);
        doc.line(17, y, 193, y);
      }

      const titleY = y + 5.6;
      doc.setFont(serif, 'bold');
      doc.setFontSize(12);
      doc.setTextColor(...ESPRESSO_RGB);
      const lookTitle = `Look ${lk.look}`;
      doc.text(txt(lookTitle), 17, titleY);

      const titleW = doc.getTextWidth(txt(lookTitle));
      doc.setFont(sans, 'bold');
      doc.setFontSize(6.4);
      doc.setTextColor(...MUTED_RGB);
      doc.text(txt(`GR ${lk.gr}`), 17 + titleW + 3, titleY - 0.3);

      // Right side completeness % + inline metrics
      const pctText = `${lk.completeness.toFixed(0)}%`;
      doc.setFont(serif, 'bold');
      doc.setFontSize(11.5);
      doc.setTextColor(...(lk.completeness >= 100 ? MATCHED_GREEN_RGB : GOLD_RGB));
      doc.text(pctText, 193, titleY - 0.3, {align: 'right'});
      const pctW = doc.getTextWidth(pctText);

      doc.setFont(sans, 'normal');
      doc.setFontSize(6.2);
      doc.setTextColor(...MUTED_RGB);
      doc.text(
        txt(
          `${lk.apparelMatched}/${lk.apparelTotal} APPAREL  ·  ${lk.units} ${pdfLang === 'en' ? 'PCS' : 'PZ'}  ·  EUR ${Math.round(lk.value).toLocaleString('it-IT')}`,
        ),
        193 - pctW - 3.5,
        titleY - 0.4,
        {align: 'right'},
      );

      y += 9.8;

      let x = 17;
      if (lk.fotolook) {
        const lookImg = await loadImageAsset(lk.fotolook);
        doc.setFillColor(...CARD_BG_RGB);
        doc.rect(x, y, cardW, cardH, 'F');

        if (!lookImg.placeholder) {
          const rect = fitContainRect(
            lookImg.width,
            lookImg.height,
            x + 0.5,
            y + 0.5,
            cardW - 1,
            cardH - 1,
          );
          try {
            doc.addImage(
              lookImg.dataUrl,
              lookImg.extension.toUpperCase(),
              rect.x,
              rect.y,
              rect.w,
              rect.h,
              lookImg.alias,
              'FAST',
            );
          } catch {
            // ignore unsupported image decode
          }
        }

        doc.setDrawColor(...GOLD_RGB);
        doc.setLineWidth(0.32);
        doc.rect(x, y, cardW, cardH);

        const badgeText = `LOOK ${lk.look}`;
        doc.setFont(sans, 'bold');
        doc.setFontSize(5);
        const badgeW = Math.min(cardW - 2, doc.getTextWidth(txt(badgeText)) + 3);
        doc.setFillColor(...GOLD_RGB);
        doc.rect(x, y, badgeW, 3.8, 'F');
        doc.setTextColor(251, 248, 241);
        doc.text(txt(badgeText), x + 1.4, y + 2.65);

        doc.setFont(serif, 'normal');
        doc.setFontSize(7.2);
        doc.setTextColor(...ESPRESSO_RGB);
        doc.text(txt(`Look ${lk.look}`), x, y + cardH + 3.4);
        doc.setFont(sans, 'normal');
        doc.setFontSize(5.4);
        doc.setTextColor(...MUTED_RGB);
        doc.text(txt(`GR ${lk.gr} · FOTOLOOK`), x, y + cardH + 6.5);

        x += stepX;
      }

      for (const item of lk.items) {
        if (x + cardW > 194) {
          x = 17;
          y += rowStepY;
          ensureBlockSpace(
            rowStepY + 3,
            `Look ${lk.look} cont.`,
          );
        }

        doc.setFillColor(...CARD_BG_RGB);
        doc.rect(x, y, cardW, cardH, 'F');

        if (item.photo) {
          const img = await loadImageAsset(item.photo);
          if (!img.placeholder) {
            const rect = fitContainRect(
              img.width,
              img.height,
              x + 0.5,
              y + 0.5,
              cardW - 1,
              cardH - 1,
            );
            try {
              doc.addImage(
                img.dataUrl,
                img.extension.toUpperCase(),
                rect.x,
                rect.y,
                rect.w,
                rect.h,
                img.alias,
                'FAST',
              );
            } catch {
              // ignore unsupported image decode
            }
          }
        }

        doc.setDrawColor(...(item.matched ? SOFT_BORDER_RGB : MISSING_RED_RGB));
        doc.setLineWidth(item.matched ? 0.25 : 0.35);
        doc.rect(x, y, cardW, cardH);

        const statusText = item.matched
          ? pdfLang === 'en'
            ? 'ORDERED'
            : 'ORDINATO'
          : pdfLang === 'en'
            ? 'MISSING'
            : 'MANCANTE';
        doc.setFont(sans, 'bold');
        doc.setFontSize(5);
        const statusW = doc.getTextWidth(statusText) + 3;
        doc.setFillColor(...(item.matched ? MATCHED_GREEN_RGB : MISSING_RED_RGB));
        doc.rect(x, y, statusW, 3.8, 'F');
        doc.setTextColor(251, 248, 241);
        doc.text(statusText, x + 1.4, y + 2.65);

        const itemLabel = [item.model, item.colorCode]
          .filter(Boolean)
          .join(' - ')
          .toUpperCase();
        doc.setFont(serif, 'normal');
        doc.setFontSize(6.9);
        doc.setTextColor(...ESPRESSO_RGB);
        const wrappedLines = (
          doc.splitTextToSize(txt(itemLabel), cardW) as string[]
        ).slice(0, 2);
        const lineBaseY = y + cardH + 3.4;
        wrappedLines.forEach((line, idx) => {
          doc.text(line, x, lineBaseY + idx * 2.9);
        });

        const metricY = lineBaseY + Math.max(1, wrappedLines.length) * 2.9 + 0.3;
        doc.setFont(sans, 'normal');
        doc.setFontSize(5.6);
        doc.setTextColor(...GOLD_RGB);
        doc.text(
          txt(
            `${item.units} ${pdfLang === 'en' ? 'pcs' : 'pz'} · EUR ${Math.round(item.value).toLocaleString('it-IT')}`,
          ),
          x,
          metricY,
        );

        x += stepX;
      }

      y += rowStepY;

      if (lk.missingLabels.length > 0) {
        const missingPrefix =
          pdfLang === 'en' ? 'Missing to complete' : 'Mancanti per completare';
        const missingText = `${missingPrefix}: ${lk.missingLabels.join(', ')}`;
        doc.setFont(sans, 'normal');
        doc.setFontSize(6.0);
        doc.setTextColor(...MUTED_RGB);
        const missingLines = (
          doc.splitTextToSize(txt(missingText), 176) as string[]
        ).slice(0, 2);
        ensureBlockSpace(
          missingLines.length * 3.1 + 2.5,
          pdfLang === 'en' ? 'cont.' : 'continua',
        );
        missingLines.forEach((line, idx) => {
          doc.text(line, 17, y + idx * 3.1);
        });
        y += missingLines.length * 3.1 + 2.5;
      } else {
        y += 2;
      }
    }

    // 2. Proposals exclusively integrating THIS Garderobe (below the looks)
    const minProposalBlockH = blk.proposals.length > 0 ? 11 + propRowStepY : 14;
    ensureBlockSpace(
      minProposalBlockH,
      pdfLang === 'en' ? 'proposals cont.' : 'proposte continua',
    );

    y += 1;
    doc.setFillColor(247, 243, 235);
    doc.rect(17, y, 176, 6.2, 'F');
    doc.setFillColor(...CAMEL_RGB);
    doc.rect(17, y, 2.0, 6.2, 'F');

    doc.setFont(sans, 'bold');
    doc.setFontSize(7.1);
    doc.setTextColor(...NAVY_RGB);
    doc.text(
      txt(
        pdfLang === 'en'
          ? `PROPOSED GARMENTS TO COMPLETE GARDEROBE ${blk.gr} (${blk.proposals.length})`
          : `PROPOSTE CAPI DA ORDINARE PER INTEGRARE GARDEROBE ${blk.gr} (${blk.proposals.length})`,
      ),
      21,
      y + 4.3,
    );
    y += 8.2;

    if (blk.proposals.length === 0) {
      doc.setFont(sans, 'normal');
      doc.setFontSize(6.9);
      doc.setTextColor(...MUTED_RGB);
      doc.text(
        txt(
          pdfLang === 'en'
            ? `No missing ${priorityMacro === 'BALANCED' ? 'TOP/BOTTOM' : priorityMacro} garments to complete looks in Garderobe ${blk.gr}.`
            : `Nessun capo ${priorityMacro === 'BALANCED' ? 'TOP/BOTTOM' : priorityMacro} mancante da integrare nei figurini del Garderobe ${blk.gr}.`,
        ),
        17,
        y + 1.5,
      );
      y += 5.5;
    } else {
      for (let i = 0; i < blk.proposals.length; i += 2) {
        const rowProps = blk.proposals.slice(i, i + 2);
        ensureBlockSpace(
          propRowStepY,
          pdfLang === 'en' ? 'proposals cont.' : 'proposte continua',
        );

        for (let c = 0; c < rowProps.length; c++) {
          const prop = rowProps[c];
          const px = 17 + c * (propW + propGapX);

          const propBgRgb: [number, number, number] = prop.alreadyOrdered
            ? [246, 244, 240]
            : [253, 251, 245];
          doc.setFillColor(...propBgRgb);
          doc.setDrawColor(...(prop.alreadyOrdered ? SOFT_BORDER_RGB : CAMEL_RGB));
          doc.setLineWidth(0.28);
          doc.rect(px, y, propW, propH, 'FD');

          const imgBoxX = px + 2.5;
          const imgBoxY = y + 2;
          const imgBoxW = 14;
          const imgBoxH = 19;
          doc.setFillColor(...CARD_BG_RGB);
          doc.rect(imgBoxX, imgBoxY, imgBoxW, imgBoxH, 'F');

          if (prop.image) {
            const gImg = await loadImageAsset(prop.image);
            if (!gImg.placeholder) {
              const rect = fitContainRect(
                gImg.width,
                gImg.height,
                imgBoxX + 0.4,
                imgBoxY + 0.4,
                imgBoxW - 0.8,
                imgBoxH - 0.8,
              );
              try {
                doc.addImage(
                  gImg.dataUrl,
                  gImg.extension.toUpperCase(),
                  rect.x,
                  rect.y,
                  rect.w,
                  rect.h,
                  gImg.alias,
                  'FAST',
                );
              } catch {
                // ignore unsupported image decode
              }
            }
          }
          doc.setDrawColor(...SOFT_BORDER_RGB);
          doc.setLineWidth(0.2);
          doc.rect(imgBoxX, imgBoxY, imgBoxW, imgBoxH);

          const tx = px + 18.5;
          // Line 1: Model name + Macro badge on right
          doc.setFont(serif, 'bold');
          doc.setFontSize(7.6);
          doc.setTextColor(...NAVY_RGB);
          doc.text(txt(prop.styleName.toUpperCase()).slice(0, 22), tx, y + 5.2);

          const macroFill: [number, number, number] =
            prop.macroAnalisi === 'TOP' ? NAVY_RGB : CAMEL_RGB;
          doc.setFillColor(...macroFill);
          doc.rect(px + propW - 14.5, y + 2.2, 12.2, 3.8, 'F');
          doc.setFont(sans, 'bold');
          doc.setFontSize(5.2);
          doc.setTextColor(251, 248, 241);
          doc.text(prop.macroAnalisi, px + propW - 8.4, y + 4.9, {align: 'center'});

          // Sub-badge below pill: DA ORDINARE / GIA ORDINATO
          doc.setFont(sans, 'bold');
          doc.setFontSize(4.9);
          doc.setTextColor(...(prop.alreadyOrdered ? MUTED_RGB : GOLD_RGB));
          doc.text(
            txt(
              prop.alreadyOrdered
                ? pdfLang === 'en'
                  ? `ORD. (${prop.orderedUnits})`
                  : `GIA ORD. (${prop.orderedUnits})`
                : pdfLang === 'en'
                  ? 'TO ORDER'
                  : 'DA ORDINARE',
            ),
            px + propW - 2.3,
            y + 9.2,
            {align: 'right'},
          );

          // Line 2: Code + Subgroup
          doc.setFont(sans, 'normal');
          doc.setFontSize(6.0);
          doc.setTextColor(...MUTED_RGB);
          doc.text(
            txt(`#${prop.styleNumber} · ${prop.sottogruppo}`).slice(0, 32),
            tx,
            y + 9.4,
          );

          // Line 3: Color
          doc.setFont(sans, 'normal');
          doc.setFontSize(6.2);
          doc.setTextColor(...ESPRESSO_RGB);
          doc.text(txt(prop.colorLabel).slice(0, 34), tx, y + 13.8);

          // Line 4: Explicit look(s) completed
          doc.setFont(sans, 'bold');
          doc.setFontSize(6.1);
          doc.setTextColor(...(prop.alreadyOrdered ? MUTED_RGB : MATCHED_GREEN_RGB));
          const lookLine =
            !prop.alreadyOrdered && prop.completesLooks.length > 0
              ? `${pdfLang === 'en' ? 'Completes Look' : 'Completa Look'}: ${prop.completesLooks.slice(0, 7).join(', ')}${prop.completesLooks.length > 7 ? ` (+${prop.completesLooks.length - 7})` : ''}`
              : `${pdfLang === 'en' ? 'In Garderobe Look' : 'Presente nei Look'}: ${prop.inLooks.slice(0, 7).join(', ')}${prop.inLooks.length > 7 ? ` (+${prop.inLooks.length - 7})` : ''}`;
          doc.text(txt(lookLine).slice(0, 44), tx, y + 19.2);
        }

        y += propRowStepY;
      }
    }

    // Close outer frame around Garderobe block + breathing gap
    drawFrameBox(frameStartY, y + 3);
    y += 8.5;
  }

  doc.setLineWidth(0.2);
  doc.setTextColor(...ESPRESSO_RGB);
  return y;
}

async function renderPmActiveTopBottom(opts: {
  doc: jsPDF;
  y: number;
  sectionHeading: string;
  marketLabel: string;
  pdfLang: 'it' | 'en';
  topBottomAnalysis: TopBottomRatioAnalysis;
  filteredTopBottomSkus?: TopBottomSkuItem[];
  tbMacroFilter?: string;
  tbSkuSearch?: string;
}): Promise<number> {
  const {
    doc,
    sectionHeading,
    marketLabel,
    pdfLang,
    topBottomAnalysis,
    filteredTopBottomSkus,
    tbMacroFilter = 'all',
    tbSkuSearch = '',
  } = opts;
  let y = opts.y;

  const calc = topBottomAnalysis.rebalanceCalc;
  const ratioStr =
    topBottomAnalysis.orderTopBottomSkuRatio !== null
      ? topBottomAnalysis.orderTopBottomSkuRatio.toFixed(2)
      : 'N/A';

  // 1. Diagnosis Banner (with exact additive formula when off-target)
  const boxLinesTitle = doc.splitTextToSize(
    pdfSafe(topBottomAnalysis.diagnosisTitle),
    132,
  ) as string[];
  const boxLinesDetail = doc.splitTextToSize(
    pdfSafe(topBottomAnalysis.diagnosisDetail),
    132,
  ) as string[];

  const sideLabel = calc.addTarget === 'BOTTOM' ? 'BOTTOM' : 'TOP';
  const formulaText =
    calc.addTarget === 'BOTTOM'
      ? `Formula: ceil((${topBottomAnalysis.orderTopSkus} / 1.57) - ${topBottomAnalysis.orderBottomSkus}) = ${calc.exactTargetCount.toFixed(2)} - ${topBottomAnalysis.orderBottomSkus} = ${calc.xExact.toFixed(2)} ${sideLabel}`
      : calc.addTarget === 'TOP'
        ? `Formula: ceil((${topBottomAnalysis.orderBottomSkus} x 1.57) - ${topBottomAnalysis.orderTopSkus}) = ${calc.exactTargetCount.toFixed(2)} - ${topBottomAnalysis.orderTopSkus} = ${calc.xExact.toFixed(2)} ${sideLabel}`
        : '';
  const ceilDeltaStr =
    calc.ceilDeltaFromTarget !== null
      ? `${calc.ceilDeltaFromTarget >= 0 ? '+' : ''}${calc.ceilDeltaFromTarget.toFixed(2)}`
      : '0.00';
  const roundDeltaStr =
    calc.roundDeltaFromTarget !== null
      ? `${calc.roundDeltaFromTarget >= 0 ? '+' : ''}${calc.roundDeltaFromTarget.toFixed(2)}`
      : '0.00';
  const showRoundAlt =
    calc.roundAdd > 0 &&
    calc.roundAdd !== calc.ceilAdd &&
    calc.roundNewRatio !== null;

  const ceilOptionLine =
    calc.addTarget !== 'NONE'
      ? pdfLang === 'en'
        ? `Recommended Ceiling: +${calc.ceilAdd} ${sideLabel} SKUs  |  New total ${sideLabel}: ${calc.ceilNewTotal}  |  New Ratio: ${calc.ceilNewRatio?.toFixed(2) ?? 'N/A'} (${ceilDeltaStr})`
        : `Consigliata (per eccesso): +${calc.ceilAdd} ${sideLabel} SKU  |  Nuove ${sideLabel} totali: ${calc.ceilNewTotal}  |  Nuovo Ratio: ${calc.ceilNewRatio?.toFixed(2) ?? 'N/A'} (${ceilDeltaStr})`
      : '';
  const roundOptionLine = showRoundAlt
    ? pdfLang === 'en'
      ? `Standard Rounding: +${calc.roundAdd} ${sideLabel} SKUs  |  New total ${sideLabel}: ${calc.roundNewTotal}  |  New Ratio: ${calc.roundNewRatio?.toFixed(2) ?? 'N/A'} (${roundDeltaStr})`
      : `Arrotondamento standard: +${calc.roundAdd} ${sideLabel} SKU  |  Nuove ${sideLabel} totali: ${calc.roundNewTotal}  |  Nuovo Ratio: ${calc.roundNewRatio?.toFixed(2) ?? 'N/A'} (${roundDeltaStr})`
    : '';

  const calcHeight =
    calc.addTarget !== 'NONE' ? 14 + (showRoundAlt ? 5.5 : 0) : 0;
  const bannerH =
    Math.max(24, 11 + boxLinesTitle.length * 4.2 + boxLinesDetail.length * 3.8) +
    calcHeight +
    4;

  const bannerBg: [number, number, number] =
    topBottomAnalysis.status === 'optimal'
      ? [239, 249, 243]
      : topBottomAnalysis.status === 'missing'
        ? [254, 242, 242]
        : [255, 249, 237];
  const bannerBorder: [number, number, number] =
    topBottomAnalysis.status === 'optimal'
      ? [134, 239, 172]
      : topBottomAnalysis.status === 'missing'
        ? [252, 165, 165]
        : [252, 211, 77];
  const accentRgb: [number, number, number] =
    topBottomAnalysis.status === 'optimal'
      ? [21, 128, 61]
      : topBottomAnalysis.status === 'missing'
        ? [185, 28, 28]
        : [180, 83, 9];

  doc.setFillColor(...bannerBg);
  doc.setDrawColor(...bannerBorder);
  doc.setLineWidth(0.35);
  doc.rect(14, y, 182, bannerH, 'FD');
  doc.setFillColor(...accentRgb);
  doc.rect(14, y, 2.2, bannerH, 'F');

  let by = y + 6;
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(8.8);
  doc.setTextColor(...accentRgb);
  doc.text(pdfSafe(topBottomAnalysis.statusBadge), 19, by);

  // Right side Ratio vs Target summary
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(7);
  doc.setTextColor(...MUTED_RGB);
  doc.text('ORDER RATIO  |  TARGET', 192, by - 0.5, {align: 'right'});
  doc.setFont('times', 'bold');
  doc.setFontSize(14);
  doc.setTextColor(...accentRgb);
  doc.text(`${ratioStr}`, 175, by + 5.5, {align: 'right'});
  doc.setTextColor(...NAVY_RGB);
  doc.text(` / ${topBottomAnalysis.targetRatioDisplay.toFixed(2)}`, 192, by + 5.5, {
    align: 'right',
  });
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7);
  doc.setTextColor(...MUTED_RGB);
  doc.text(
    `${topBottomAnalysis.orderTopSkus} TOP / ${topBottomAnalysis.orderBottomSkus} BOTTOM SKU`,
    192,
    by + 10,
    {align: 'right'},
  );

  by += 5;
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(8.2);
  doc.setTextColor(...ESPRESSO_RGB);
  doc.text(boxLinesTitle, 19, by);
  by += boxLinesTitle.length * 4.2;

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7.6);
  doc.setTextColor(...MUTED_RGB);
  doc.text(boxLinesDetail, 19, by);
  by += boxLinesDetail.length * 3.8 + 2.5;

  if (calc.addTarget !== 'NONE') {
    doc.setDrawColor(...CAMEL_RGB);
    doc.setFillColor(253, 252, 249);
    doc.rect(19, by - 1, 173, calcHeight, 'FD');
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7.5);
    doc.setTextColor(...NAVY_RGB);
    doc.text(pdfSafe(formulaText), 21.5, by + 3.2);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7.6);
    doc.setTextColor(...GOLD_RGB);
    doc.text(pdfSafe(ceilOptionLine), 21.5, by + 8.2);
    if (showRoundAlt) {
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(7.3);
      doc.setTextColor(...ESPRESSO_RGB);
      doc.text(pdfSafe(roundOptionLine), 21.5, by + 13.0);
    }
  }

  y += bannerH + 5;

  // 2. 4-Card KPI Strip
  const topCov =
    topBottomAnalysis.catalogTopSkus > 0
      ? ((topBottomAnalysis.orderTopSkus / topBottomAnalysis.catalogTopSkus) * 100).toFixed(1)
      : '0.0';
  const bottomCov =
    topBottomAnalysis.catalogBottomSkus > 0
      ? ((topBottomAnalysis.orderBottomSkus / topBottomAnalysis.catalogBottomSkus) * 100).toFixed(1)
      : '0.0';
  const deltaStr =
    topBottomAnalysis.deltaRatio !== null
      ? `${topBottomAnalysis.deltaRatio >= 0 ? '+' : ''}${topBottomAnalysis.deltaRatio.toFixed(2)}`
      : 'N/A';
  const rebalanceCardVal =
    topBottomAnalysis.status === 'optimal'
      ? 'OK · 1.57'
      : calc.addTarget === 'BOTTOM'
        ? `+${calc.ceilAdd} BOTTOM`
        : calc.addTarget === 'TOP'
          ? `+${calc.ceilAdd} TOP`
          : 'N/A';

  const cards = [
    {
      title: pdfLang === 'en' ? 'TOP / BOTTOM RATIO' : 'RAPPORTO TOP / BOTTOM',
      val: `${ratioStr} vs ${topBottomAnalysis.targetRatioDisplay.toFixed(2)}`,
      sub: pdfLang === 'en' ? `Variance ${deltaStr}` : `Scostamento ${deltaStr}`,
      color: NAVY_RGB,
    },
    {
      title: pdfLang === 'en' ? 'ORDERED TOP SKUs' : 'TOP SKU ORDINATI',
      val: `${topBottomAnalysis.orderTopSkus} SKU`,
      sub:
        pdfLang === 'en'
          ? `Cat: ${topBottomAnalysis.catalogTopSkus} (${topCov}%) · ${topBottomAnalysis.topStylesCount} styles`
          : `Coll: ${topBottomAnalysis.catalogTopSkus} (${topCov}%) · ${topBottomAnalysis.topStylesCount} mod.`,
      color: NAVY_RGB,
    },
    {
      title: pdfLang === 'en' ? 'ORDERED BOTTOM SKUs' : 'BOTTOM SKU ORDINATI',
      val: `${topBottomAnalysis.orderBottomSkus} SKU`,
      sub:
        pdfLang === 'en'
          ? `Cat: ${topBottomAnalysis.catalogBottomSkus} (${bottomCov}%) · ${topBottomAnalysis.bottomStylesCount} styles`
          : `Coll: ${topBottomAnalysis.catalogBottomSkus} (${bottomCov}%) · ${topBottomAnalysis.bottomStylesCount} mod.`,
      color: GOLD_RGB,
    },
    {
      title: pdfLang === 'en' ? 'RECOMMENDED REBALANCE' : 'BILANCIAMENTO',
      val: rebalanceCardVal,
      sub: `${pdfLang === 'en' ? 'Units' : 'Pezzi'}: ${topBottomAnalysis.unitsRatio?.toFixed(2) ?? 'N/A'} | ${pdfLang === 'en' ? 'Val' : 'Val'}: ${topBottomAnalysis.valueRatio?.toFixed(2) ?? 'N/A'}`,
      color: accentRgb,
    },
  ];
  const cardW = 43.5;
  const cardGap = 2.66;
  cards.forEach((c, idx) => {
    const cx = 14 + idx * (cardW + cardGap);
    doc.setFillColor(...CARD_BG_RGB);
    doc.setDrawColor(...SOFT_BORDER_RGB);
    doc.rect(cx, y, cardW, 20, 'FD');
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(6.2);
    doc.setTextColor(...MUTED_RGB);
    doc.text(pdfSafe(c.title), cx + 2.5, y + 4.8);
    doc.setFont('times', 'bold');
    doc.setFontSize(12);
    doc.setTextColor(...c.color);
    doc.text(pdfSafe(c.val), cx + 2.5, y + 11.5);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6.2);
    doc.setTextColor(...MUTED_RGB);
    doc.text(pdfSafe(c.sub).slice(0, 32), cx + 2.5, y + 16.8);
  });
  y += 26;

  // 3. Visual Bar Chart (Active Order % SKU vs Full-Price Sell-Out %)
  y = ensurePmActiveSpace(doc, y, 60, sectionHeading, marketLabel, pdfLang);
  doc.setFont('times', 'bold');
  doc.setFontSize(11);
  doc.setTextColor(...NAVY_RGB);
  doc.text(
    pdfSafe(
      pdfLang === 'en'
        ? 'Order vs. Full-Price Sell-Out by Macro Analisi (%)'
        : 'Ordine vs. Sell-Out Prezzo Pieno per Macro Analisi (%)',
    ),
    14,
    y,
  );
  // Legend right aligned
  doc.setFillColor(...NAVY_RGB);
  doc.rect(118, y - 3.2, 3.2, 3.2, 'F');
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7.1);
  doc.setTextColor(...ESPRESSO_RGB);
  doc.text(pdfLang === 'en' ? 'Order (% SKU)' : 'Ordine (% SKU)', 122.5, y - 0.6);
  doc.setFillColor(...SAGE_RGB);
  doc.rect(152, y - 3.2, 3.2, 3.2, 'F');
  doc.text(
    pdfLang === 'en' ? 'Full-Price Sell-Out (%)' : 'Sell-Out P. Pieno (%)',
    156.5,
    y - 0.6,
  );

  doc.setDrawColor(...CAMEL_RGB);
  doc.line(14, y + 1.8, 196, y + 1.8);
  y += 6.5;

  if (!topBottomAnalysis.hasSellOutData) {
    doc.setFont('helvetica', 'italic');
    doc.setFontSize(6.9);
    doc.setTextColor(...MUTED_RGB);
    doc.text(
      pdfSafe(
        pdfLang === 'en'
          ? 'Note: upload a Sell-Out file to populate full-price sell-out % per Macro Analisi.'
          : 'Nota: carica un file Sell-Out per visualizzare la % venduta a prezzo pieno per Macro Analisi.',
      ),
      14,
      y - 1,
    );
    y += 4;
  }

  const maxPct = Math.max(
    10,
    ...topBottomAnalysis.macroBreakdown.map((m) =>
      Math.max(m.orderSkuPct, m.sellOutFullPricePct),
    ),
  );
  const barMaxW = 102;
  for (const m of topBottomAnalysis.macroBreakdown) {
    if (m.orderSkus === 0 && m.catalogSkus === 0 && m.sellOutPurchased === 0) continue;
    y = ensurePmActiveSpace(doc, y, 9.5, sectionHeading, marketLabel, pdfLang);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7.3);
    doc.setTextColor(...ESPRESSO_RGB);
    doc.text(pdfSafe(m.label).slice(0, 22), 14, y + 3.2);

    // Order bar
    const ordW = (m.orderSkuPct / maxPct) * barMaxW;
    doc.setFillColor(...NAVY_RGB);
    if (ordW > 0.3) doc.rect(54, y, ordW, 2.7, 'F');
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6.6);
    doc.setTextColor(...NAVY_RGB);
    doc.text(`${m.orderSkuPct.toFixed(1)}% (${m.orderSkus} SKU)`, 55.5 + ordW, y + 2.3);

    // Full-Price Sell-Out bar
    const soW = (m.sellOutFullPricePct / maxPct) * barMaxW;
    doc.setFillColor(...SAGE_RGB);
    if (soW > 0.3) doc.rect(54, y + 3.2, soW, 2.7, 'F');
    doc.setTextColor(...SAGE_RGB);
    const soLbl =
      m.sellOutPurchased > 0
        ? `${m.sellOutFullPricePct.toFixed(1)}% (${m.sellOutFullPriceSold}/${m.sellOutPurchased} pz)`
        : '—';
    doc.text(pdfSafe(soLbl), 55.5 + soW, y + 5.5);

    y += 8.2;
  }

  // Chart TOTALE bar
  y = ensurePmActiveSpace(doc, y, 6.5, sectionHeading, marketLabel, pdfLang);
  doc.setFillColor(237, 227, 210);
  doc.rect(14, y - 0.5, 182, 5.2, 'F');
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(7.2);
  doc.setTextColor(...NAVY_RGB);
  doc.text(pdfLang === 'en' ? 'TOTAL' : 'TOTALE', 16, y + 3.1);
  doc.text(
    pdfSafe(
      topBottomAnalysis.hasSellOutData
        ? `${pdfLang === 'en' ? 'Order' : 'Ordine'}: 100.0% (${topBottomAnalysis.totalOrderedSkus} SKU)  |  ${pdfLang === 'en' ? 'Full-Price Sell-Out' : 'Sell-Out P. Pieno'}: ${topBottomAnalysis.totalSellOutFullPricePct.toFixed(1)}% (${topBottomAnalysis.totalSellOutFullPriceSold}/${topBottomAnalysis.totalSellOutPurchased} pz)`
        : `${pdfLang === 'en' ? 'Order' : 'Ordine'}: 100.0% (${topBottomAnalysis.totalOrderedSkus} SKU)  |  ${pdfLang === 'en' ? 'Full-Price Sell-Out' : 'Sell-Out P. Pieno'}: -`,
    ),
    194,
    y + 3.1,
    {align: 'right'},
  );
  y += 8.2;

  // 4. Full Macro Analisi Breakdown Table
  y = ensurePmActiveSpace(doc, y, 32, sectionHeading, marketLabel, pdfLang);
  doc.setFont('times', 'bold');
  doc.setFontSize(11.5);
  doc.setTextColor(...NAVY_RGB);
  doc.text(
    pdfLang === 'en'
      ? 'Full Breakdown by Macro Analisi'
      : 'Ripartizione Completa per Macro Analisi',
    14,
    y,
  );
  doc.setDrawColor(...CAMEL_RGB);
  doc.line(14, y + 1.5, 196, y + 1.5);
  y += 6;

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(6.8);
  doc.setTextColor(...CAMEL_RGB);
  doc.text('MACRO ANALISI', 14, y);
  doc.text('SKU ORD', 52, y, {align: 'right'});
  doc.text('% ORD', 67, y, {align: 'right'});
  doc.text('SKU COL', 82, y, {align: 'right'});
  doc.text('COPERT.', 98, y, {align: 'right'});
  doc.text('MOD.', 111, y, {align: 'right'});
  doc.text('PEZZI', 125, y, {align: 'right'});
  doc.text('PZ/SKU', 139, y, {align: 'right'});
  doc.text('SO PP %', 169, y, {align: 'right'});
  doc.text('BUDGET EUR', 196, y, {align: 'right'});
  y += 4.5;

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7.3);
  const macroRows = topBottomAnalysis.macroBreakdown.filter(
    (m) => m.orderSkus > 0 || m.catalogSkus > 0 || m.sellOutPurchased > 0,
  );
  for (const m of macroRows) {
    y = ensurePmActiveSpace(doc, y, 5.2, sectionHeading, marketLabel, pdfLang);
    if (m.macro === 'TOP' || m.macro === 'BOTTOM') {
      doc.setFillColor(250, 245, 235);
      doc.rect(14, y - 3.3, 182, 4.6, 'F');
      doc.setFont('helvetica', 'bold');
    } else {
      doc.setFont('helvetica', 'normal');
    }
    doc.setTextColor(...ESPRESSO_RGB);
    doc.text(pdfSafe(m.label).slice(0, 20), 14, y);
    doc.text(String(m.orderSkus), 52, y, {align: 'right'});
    doc.text(`${m.orderSkuPct.toFixed(1)}%`, 67, y, {align: 'right'});
    doc.text(String(m.catalogSkus), 82, y, {align: 'right'});
    doc.text(`${m.assortmentCoveragePct.toFixed(1)}%`, 98, y, {align: 'right'});
    doc.text(String(m.orderStyles), 111, y, {align: 'right'});
    doc.text(m.orderUnits.toLocaleString('it-IT'), 125, y, {align: 'right'});
    doc.text(m.avgUnitsPerSku.toFixed(1), 139, y, {align: 'right'});
    doc.setTextColor(...SAGE_RGB);
    doc.text(
      m.sellOutPurchased > 0
        ? `${m.sellOutFullPricePct.toFixed(1)}% (${m.sellOutFullPriceSold}/${m.sellOutPurchased})`
        : '-',
      169,
      y,
      {align: 'right'},
    );
    doc.setTextColor(...ESPRESSO_RGB);
    doc.text(Math.round(m.orderValue).toLocaleString('it-IT'), 196, y, {align: 'right'});
    y += 4.8;
  }

  if (macroRows.length > 0) {
    const sumOrdSkus = macroRows.reduce((s, r) => s + r.orderSkus, 0);
    const sumOrdSkuPct = macroRows.reduce((s, r) => s + r.orderSkuPct, 0);
    const sumCatSkus = macroRows.reduce((s, r) => s + r.catalogSkus, 0);
    const totalCovPct = sumCatSkus > 0 ? (sumOrdSkus / sumCatSkus) * 100 : 0;
    const sumStyles = macroRows.reduce((s, r) => s + r.orderStyles, 0);
    const sumUnits = macroRows.reduce((s, r) => s + r.orderUnits, 0);
    const avgDepth = sumOrdSkus > 0 ? sumUnits / sumOrdSkus : 0;
    const sumValue = macroRows.reduce((s, r) => s + r.orderValue, 0);

    y = ensurePmActiveSpace(doc, y, 6.2, sectionHeading, marketLabel, pdfLang);
    doc.setDrawColor(...CAMEL_RGB);
    doc.setLineWidth(0.35);
    doc.line(14, y - 3.6, 196, y - 3.6);
    doc.setFillColor(237, 227, 210);
    doc.rect(14, y - 3.4, 182, 5.2, 'F');
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7.3);
    doc.setTextColor(...NAVY_RGB);
    doc.text(pdfLang === 'en' ? 'TOTAL' : 'TOTALE', 15.5, y);
    doc.text(String(sumOrdSkus), 52, y, {align: 'right'});
    doc.text(`${sumOrdSkuPct.toFixed(1)}%`, 67, y, {align: 'right'});
    doc.text(String(sumCatSkus), 82, y, {align: 'right'});
    doc.text(`${totalCovPct.toFixed(1)}%`, 98, y, {align: 'right'});
    doc.text(String(sumStyles), 111, y, {align: 'right'});
    doc.text(sumUnits.toLocaleString('it-IT'), 125, y, {align: 'right'});
    doc.text(avgDepth.toFixed(1), 139, y, {align: 'right'});
    doc.setTextColor(...SAGE_RGB);
    doc.text(
      topBottomAnalysis.hasSellOutData
        ? `${topBottomAnalysis.totalSellOutFullPricePct.toFixed(1)}% (${topBottomAnalysis.totalSellOutFullPriceSold}/${topBottomAnalysis.totalSellOutPurchased})`
        : '-',
      169,
      y,
      {align: 'right'},
    );
    doc.setTextColor(...NAVY_RGB);
    doc.text(Math.round(sumValue).toLocaleString('it-IT'), 195, y, {align: 'right'});
    y += 5.4;
  }

  y += 3;

  // 5. TOP vs BOTTOM Subgroups Breakdown
  y = ensurePmActiveSpace(doc, y, 28, sectionHeading, marketLabel, pdfLang);
  doc.setFont('times', 'bold');
  doc.setFontSize(11.5);
  doc.setTextColor(...NAVY_RGB);
  doc.text(
    pdfLang === 'en'
      ? 'TOP vs. BOTTOM Subgroups Breakdown'
      : 'Dettaglio Sottogruppi TOP vs. BOTTOM',
    14,
    y,
  );
  doc.setDrawColor(...CAMEL_RGB);
  doc.line(14, y + 1.5, 196, y + 1.5);
  y += 6;

  const sgSections = [
    {
      title: pdfLang === 'en' ? 'TOP Families' : 'Famiglie TOP',
      totalLabel: pdfLang === 'en' ? 'TOTAL TOP FAMILIES' : 'TOTALE FAMIGLIE TOP',
      items: topBottomAnalysis.topSubgroups,
    },
    {
      title: pdfLang === 'en' ? 'BOTTOM Families' : 'Famiglie BOTTOM',
      totalLabel: pdfLang === 'en' ? 'TOTAL BOTTOM FAMILIES' : 'TOTALE FAMIGLIE BOTTOM',
      items: topBottomAnalysis.bottomSubgroups,
    },
  ];
  for (const sec of sgSections) {
    y = ensurePmActiveSpace(doc, y, 12, sectionHeading, marketLabel, pdfLang);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8);
    doc.setTextColor(...CAMEL_RGB);
    doc.text(sec.title.toUpperCase(), 14, y);
    doc.text('ORD. / COLL. SKU', 120, y, {align: 'right'});
    doc.text(pdfLang === 'en' ? 'UNITS' : 'PEZZI', 155, y, {align: 'right'});
    doc.text(pdfLang === 'en' ? '% GROUP' : '% GRUPPO', 196, y, {align: 'right'});
    y += 4.3;
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.6);
    doc.setTextColor(...ESPRESSO_RGB);
    for (const sg of sec.items) {
      y = ensurePmActiveSpace(doc, y, 4.8, sectionHeading, marketLabel, pdfLang);
      doc.text(pdfSafe(sg.sottogruppo), 14, y);
      doc.text(`${sg.orderSkus} / ${sg.catalogSkus}`, 120, y, {align: 'right'});
      doc.text(sg.orderUnits.toLocaleString('it-IT'), 155, y, {align: 'right'});
      doc.text(`${sg.shareInsideMacroPct.toFixed(1)}%`, 196, y, {align: 'right'});
      y += 4.3;
    }
    if (sec.items.length > 0) {
      const sgOrdSkus = sec.items.reduce((s, sg) => s + sg.orderSkus, 0);
      const sgCatSkus = sec.items.reduce((s, sg) => s + sg.catalogSkus, 0);
      const sgUnits = sec.items.reduce((s, sg) => s + sg.orderUnits, 0);
      const sgShare = sec.items.reduce((s, sg) => s + sg.shareInsideMacroPct, 0);
      y = ensurePmActiveSpace(doc, y, 5.5, sectionHeading, marketLabel, pdfLang);
      doc.setFillColor(237, 227, 210);
      doc.rect(14, y - 3.2, 182, 4.8, 'F');
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(7.5);
      doc.setTextColor(...NAVY_RGB);
      doc.text(sec.totalLabel, 15.5, y);
      doc.text(`${sgOrdSkus} / ${sgCatSkus}`, 120, y, {align: 'right'});
      doc.text(sgUnits.toLocaleString('it-IT'), 155, y, {align: 'right'});
      doc.text(`${sgShare.toFixed(1)}%`, 195, y, {align: 'right'});
      y += 4.8;
    }
    y += 2.2;
  }

  // 6. Ordered SKUs Inventory (respecting active filter/search)
  const skuRowsToPrint = filteredTopBottomSkus ?? topBottomAnalysis.orderedSkus;
  y = ensurePmActiveSpace(doc, y, 24, sectionHeading, marketLabel, pdfLang);
  y += 2;
  doc.setFont('times', 'bold');
  doc.setFontSize(11.5);
  doc.setTextColor(...NAVY_RGB);
  const filterNote =
    tbMacroFilter !== 'all' || tbSkuSearch.trim()
      ? ` [${tbMacroFilter !== 'all' ? tbMacroFilter : 'ALL'}${tbSkuSearch.trim() ? ` · "${tbSkuSearch.trim()}"` : ''}]`
      : '';
  doc.text(
    pdfSafe(
      pdfLang === 'en'
        ? `Ordered SKU Inventory (${skuRowsToPrint.length})${filterNote}`
        : `Inventario SKU per Macro Analisi (${skuRowsToPrint.length})${filterNote}`,
    ),
    14,
    y,
  );
  doc.setDrawColor(...CAMEL_RGB);
  doc.line(14, y + 1.5, 196, y + 1.5);
  y += 5.8;

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(7);
  doc.setTextColor(...CAMEL_RGB);
  doc.text(pdfLang === 'en' ? 'STYLE / CODE' : 'MODELLO / CODICE', 14, y);
  doc.text(pdfLang === 'en' ? 'COLOR' : 'COLORE', 72, y);
  doc.text('MACRO', 112, y);
  doc.text(pdfLang === 'en' ? 'SUBGROUP' : 'SOTTOGRUPPO', 135, y);
  doc.text(pdfLang === 'en' ? 'PCS' : 'PZ', 173, y, {align: 'right'});
  doc.text('BUDGET EUR', 196, y, {align: 'right'});
  y += 4.3;

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7.2);
  doc.setTextColor(...ESPRESSO_RGB);
  for (const item of skuRowsToPrint) {
    y = ensurePmActiveSpace(doc, y, 4.8, sectionHeading, marketLabel, pdfLang);
    doc.text(pdfSafe(`${item.styleName} (#${item.styleNumber})`).slice(0, 34), 14, y);
    doc.text(pdfSafe(item.colorName).slice(0, 22), 72, y);
    doc.text(pdfSafe(item.macroAnalisi), 112, y);
    doc.text(pdfSafe(item.sottogruppo).slice(0, 20), 135, y);
    doc.text(String(item.units), 173, y, {align: 'right'});
    doc.text(Math.round(item.value).toLocaleString('it-IT'), 196, y, {align: 'right'});
    y += 4.2;
  }

  if (skuRowsToPrint.length > 0) {
    const skuTotalUnits = skuRowsToPrint.reduce((s, i) => s + i.units, 0);
    const skuTotalValue = skuRowsToPrint.reduce((s, i) => s + i.value, 0);
    y = ensurePmActiveSpace(doc, y, 5.8, sectionHeading, marketLabel, pdfLang);
    doc.setDrawColor(...CAMEL_RGB);
    doc.setLineWidth(0.35);
    doc.line(14, y - 3.3, 196, y - 3.3);
    doc.setFillColor(237, 227, 210);
    doc.rect(14, y - 3.1, 182, 5, 'F');
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7.4);
    doc.setTextColor(...NAVY_RGB);
    doc.text(
      pdfLang === 'en'
        ? `TOTAL (${skuRowsToPrint.length} SKUs)`
        : `TOTALE (${skuRowsToPrint.length} SKU)`,
      15.5,
      y,
    );
    doc.text(skuTotalUnits.toLocaleString('it-IT'), 173, y, {align: 'right'});
    doc.text(Math.round(skuTotalValue).toLocaleString('it-IT'), 195, y, {align: 'right'});
    y += 5.4;
  }

  // 7. Ordered Look Figurini & Integration Proposals Detached by Garderobe
  if (topBottomAnalysis.orderedGarderobeBlocks.length > 0) {
    y += 2;
    y = await renderTopBottomGarderobeBlocks({
      doc,
      y,
      blocks: topBottomAnalysis.orderedGarderobeBlocks,
      priorityMacro: topBottomAnalysis.recommendedPriorityMacro,
      pdfLang,
      checkSpace: (currY, needed) =>
        ensurePmActiveSpace(doc, currY, needed, sectionHeading, marketLabel, pdfLang),
    });
  }

  return y;
}

function renderPmActiveSizes(opts: {
  doc: jsPDF;
  y: number;
  sectionHeading: string;
  marketLabel: string;
  pdfLang: 'it' | 'en';
  sizeAnalysis: SizeCurveAnalysis;
  selectedSpecLabel?: string;
  idealConfig?: IdealCurveConfig;
  reconciliation?: OrderReportReconciliation;
  checkSpace?: (currY: number, needed: number) => number;
  fonts?: {sans: string; serif: string; isUnicode?: boolean};
  sectionTitle?: string;
  seasonLabel?: string;
}): number {
  const {
    doc,
    sectionHeading,
    marketLabel,
    pdfLang,
    sizeAnalysis,
    selectedSpecLabel,
    idealConfig,
    reconciliation,
  } = opts;
  const sans = opts.fonts?.sans ?? 'helvetica';
  const serif = opts.fonts?.serif ?? 'times';
  const isUnicode = Boolean(opts.fonts?.isUnicode);
  const txt = (s: string) => (isUnicode ? String(s ?? '') : pdfSafe(s));
  const ensureSpace = (currY: number, needed: number): number =>
    opts.checkSpace
      ? opts.checkSpace(currY, needed)
      : ensurePmActiveSpace(doc, currY, needed, sectionHeading, marketLabel, pdfLang);
  const season = (opts.seasonLabel?.trim() || 'FW27').toUpperCase();

  let y = opts.y;

  if (opts.sectionTitle) {
    y = ensureSpace(y, 32);
    doc.setFont(serif, 'bold');
    doc.setFontSize(11.5);
    doc.setTextColor(...NAVY_RGB);
    doc.text(txt(opts.sectionTitle), 14, y);
    doc.setDrawColor(...CAMEL_RGB);
    doc.setLineWidth(0.35);
    doc.line(14, y + 1.6, 196, y + 1.6);
    y += 6.2;
  }

  // 1. 4-Card KPI & Calibration Strip
  const specText =
    selectedSpecLabel ?? (pdfLang === 'en' ? 'All specifications' : 'Tutte le specifiche');
  const sourceShort = sizeAnalysis.hasExplicitSizeData
    ? pdfLang === 'en'
      ? 'Explicit size data'
      : 'Dati taglia espliciti'
    : pdfLang === 'en'
      ? 'Band estimation'
      : 'Stima da fascia';
  const calibStr =
    idealConfig && (idealConfig.centralBoost !== 0 || idealConfig.tailTrim !== 0)
      ? ` · ${idealConfig.centralBoost >= 0 ? '+' : ''}${idealConfig.centralBoost}/${idealConfig.tailTrim >= 0 ? '-' : '+'}${Math.abs(idealConfig.tailTrim)} pt`
      : '';
  const coreDelta = sizeAnalysis.coreSizeActualPct - sizeAnalysis.coreSizeBenchmarkPct;
  const bandDelta =
    sizeAnalysis.centralBandActualPct - sizeAnalysis.centralBandBenchmarkPct;

  const cards = [
    {
      title: pdfLang === 'en' ? 'SPECIFICATION & SOURCE' : 'SPECIFICA & FONTE',
      val: specText.slice(0, 20),
      sub: `${sourceShort}${calibStr}`,
      color: NAVY_RGB,
    },
    {
      title: pdfLang === 'en' ? 'SCOPE TOTAL' : 'TOTALE IN ANALISI',
      val: `${sizeAnalysis.totalUnits.toLocaleString('it-IT')} pz`,
      sub: `EUR ${Math.round(sizeAnalysis.totalValue).toLocaleString('it-IT')}`,
      color: NAVY_RGB,
    },
    {
      title: pdfLang === 'en' ? 'CORE SIZE 46 (M)' : 'BARICENTRO 46 (M)',
      val: `${sizeAnalysis.coreSizeActualPct.toFixed(1)}% vs ${sizeAnalysis.coreSizeBenchmarkPct.toFixed(1)}%`,
      sub: `${coreDelta >= 0 ? '+' : ''}${coreDelta.toFixed(1)} pp${sizeAnalysis.suggestedExtraOnCore > 0 ? ` (+${sizeAnalysis.suggestedExtraOnCore} pz)` : ''}`,
      color: coreDelta <= -2 ? MISSING_RED_RGB : coreDelta >= 2 ? GOLD_RGB : MATCHED_GREEN_RGB,
    },
    {
      title: pdfLang === 'en' ? 'CENTRAL BAND 44-48' : 'FASCIA 44-48 (S/M/L)',
      val: `${sizeAnalysis.centralBandActualPct.toFixed(1)}%`,
      sub: `Benchmark ${sizeAnalysis.centralBandBenchmarkPct.toFixed(1)}% (${bandDelta >= 0 ? '+' : ''}${bandDelta.toFixed(1)} pp)`,
      color: GOLD_RGB,
    },
  ];
  const cardW = 43.5;
  const cardGap = 2.66;
  cards.forEach((c, idx) => {
    const cx = 14 + idx * (cardW + cardGap);
    doc.setFillColor(...CARD_BG_RGB);
    doc.setDrawColor(...SOFT_BORDER_RGB);
    doc.rect(cx, y, cardW, 20, 'FD');
    doc.setFont(sans, 'bold');
    doc.setFontSize(6.2);
    doc.setTextColor(...MUTED_RGB);
    doc.text(txt(c.title), cx + 2.5, y + 4.8);
    doc.setFont(serif, 'bold');
    doc.setFontSize(11);
    doc.setTextColor(...c.color);
    doc.text(txt(c.val), cx + 2.5, y + 11.5);
    doc.setFont(sans, 'normal');
    doc.setFontSize(6.1);
    doc.setTextColor(...MUTED_RGB);
    doc.text(txt(c.sub).slice(0, 32), cx + 2.5, y + 16.8);
  });
  y += 26;

  // 2. Vector Chart: Distribuzione Ordine vs. Curva Benchmark (matching UI card layout)
  const chartBoxH = 82;
  y = ensureSpace(y, chartBoxH + 4);
  doc.setFillColor(253, 252, 249);
  doc.setDrawColor(...SOFT_BORDER_RGB);
  doc.setLineWidth(0.3);
  doc.rect(14, y, 182, chartBoxH, 'FD');

  const chartTitle =
    pdfLang === 'en'
      ? `Order ${season} Distribution vs. Benchmark Curve`
      : `Distribuzione Ordine ${season} vs. Curva Benchmark`;
  doc.setFont(serif, 'bold');
  doc.setFontSize(11.5);
  doc.setTextColor(...NAVY_RGB);
  doc.text(txt(chartTitle), 18, y + 6.8);

  const rightSummary = `${sizeAnalysis.totalUnits.toLocaleString('it-IT')} ${pdfLang === 'en' ? 'pcs' : 'pz'} · ${isUnicode ? '€' : 'EUR'} ${Math.round(sizeAnalysis.totalValue).toLocaleString('it-IT')}`;
  doc.setFont(sans, 'normal');
  doc.setFontSize(7.2);
  doc.setTextColor(...MUTED_RGB);
  doc.text(txt(rightSummary), 192, y + 6.8, {align: 'right'});

  const scaleDesc =
    pdfLang === 'en'
      ? `Spec: ${specText} · Full scale: 38/40 (XS) · 42/44 (S) · 46 (M) · 48 (L) · 50 (XL)`
      : `Specifica: ${specText} · Scala completa: 38/40 (XS) · 42/44 (S) · 46 (M) · 48 (L) · 50 (XL)`;
  doc.setFont(sans, 'normal');
  doc.setFontSize(6.6);
  doc.setTextColor(...MUTED_RGB);
  doc.text(txt(scaleDesc), 18, y + 11.2);

  const plotX = 27;
  const plotY = y + 16.5;
  const plotW = 163;
  const plotH = 44.5;
  const maxVal = Math.max(
    28,
    ...sizeAnalysis.points.map((p) =>
      Math.max(p.actualPct, p.idealPct, p.sellOutPct ?? 0),
    ),
  );
  const yTopPct = maxVal <= 32 ? 32 : Math.ceil(maxVal / 10) * 10;
  const stepPct = yTopPct === 32 ? 8 : yTopPct <= 40 ? 10 : 15;

  // Grid lines & Y labels
  doc.setFont(sans, 'normal');
  doc.setFontSize(6.3);
  for (let pv = 0; pv <= yTopPct; pv += stepPct) {
    const gy = plotY + plotH - (pv / yTopPct) * plotH;
    if (pv === 0) {
      doc.setDrawColor(...CAMEL_RGB);
      doc.setLineWidth(0.35);
      doc.line(plotX, gy, plotX + plotW, gy);
    } else {
      doc.setDrawColor(225, 217, 204);
      doc.setLineWidth(0.2);
      doc.setLineDashPattern([1, 1], 0);
      doc.line(plotX, gy, plotX + plotW, gy);
      doc.setLineDashPattern([], 0);
    }
    doc.setTextColor(...MUTED_RGB);
    doc.text(`${pv}%`, plotX - 2, gy + 1.8, {align: 'right'});
  }
  doc.setDrawColor(225, 217, 204);
  doc.setLineWidth(0.2);
  doc.line(plotX, plotY, plotX, plotY + plotH);

  // Smooth Catmull-Rom segment builder
  const buildSmoothPolyline = (
    coords: Array<{x: number; y: number}>,
  ): Array<{x: number; y: number}> => {
    if (coords.length < 2) return coords;
    const out: Array<{x: number; y: number}> = [];
    const subSteps = 12;
    for (let i = 0; i < coords.length - 1; i++) {
      const p0 = coords[Math.max(0, i - 1)];
      const p1 = coords[i];
      const p2 = coords[i + 1];
      const p3 = coords[Math.min(coords.length - 1, i + 2)];
      for (let s = 0; s < subSteps; s++) {
        const t = s / subSteps;
        const t2 = t * t;
        const t3 = t2 * t;
        const sx =
          0.5 *
          (2 * p1.x +
            (-p0.x + p2.x) * t +
            (2 * p0.x - 5 * p1.x + 4 * p2.x - p3.x) * t2 +
            (-p0.x + 3 * p1.x - 3 * p2.x + p3.x) * t3);
        const syRaw =
          0.5 *
          (2 * p1.y +
            (-p0.y + p2.y) * t +
            (2 * p0.y - 5 * p1.y + 4 * p2.y - p3.y) * t2 +
            (-p0.y + 3 * p1.y - 3 * p2.y + p3.y) * t3);
        const sy = Math.max(plotY, Math.min(plotY + plotH, syRaw));
        out.push({x: sx, y: sy});
      }
    }
    out.push(coords[coords.length - 1]);
    return out;
  };

  // Bars & point coordinates
  const pts = sizeAnalysis.points;
  if (pts.length > 0) {
    const slotW = plotW / pts.length;
    const barW = Math.min(11, slotW * 0.44);
    const idealCoords: Array<{x: number; y: number; pct: number}> = [];
    const sellOutCoords: Array<{x: number; y: number; pct: number}> = [];

    // Vertical dashed grid lines at each slot center
    doc.setDrawColor(232, 226, 216);
    doc.setLineWidth(0.2);
    doc.setLineDashPattern([1, 1], 0);
    pts.forEach((_, idx) => {
      const cx = plotX + (idx + 0.5) * slotW;
      doc.line(cx, plotY, cx, plotY + plotH);
    });
    doc.setLineDashPattern([], 0);

    pts.forEach((pt, idx) => {
      const cx = plotX + (idx + 0.5) * slotW;
      const barH = Math.max(0, (pt.actualPct / yTopPct) * plotH);
      const barY = plotY + plotH - barH;

      doc.setFillColor(...NAVY_RGB);
      if (barH > 0.3) {
        doc.rect(cx - barW / 2, barY, barW, barH, 'F');
      }
      if (pt.size === '46') {
        doc.setDrawColor(...CAMEL_RGB);
        doc.setLineWidth(0.45);
        doc.rect(cx - barW / 2, barY, barW, Math.max(0.5, barH), 'D');
      }

      // Actual % above bar
      doc.setFont(sans, 'bold');
      doc.setFontSize(6.0);
      doc.setTextColor(...NAVY_RGB);
      doc.text(`${pt.actualPct.toFixed(1)}%`, cx, Math.max(plotY + 2.5, barY - 1.4), {
        align: 'center',
      });

      // X-axis label
      doc.setFont(sans, pt.size === '46' ? 'bold' : 'normal');
      doc.setFontSize(6.5);
      doc.setTextColor(...(pt.size === '46' ? NAVY_RGB : ESPRESSO_RGB));
      doc.text(txt(pt.sizeLabel), cx, plotY + plotH + 4.4, {align: 'center'});
      if (pt.size === '46') {
        doc.setFontSize(5.2);
        doc.setTextColor(...GOLD_RGB);
        doc.text('CORE', cx, plotY + plotH + 7.6, {align: 'center'});
      }

      idealCoords.push({
        x: cx,
        y: plotY + plotH - (pt.idealPct / yTopPct) * plotH,
        pct: pt.idealPct,
      });
      if (sizeAnalysis.hasSellOutBenchmark && pt.sellOutPct !== null) {
        sellOutCoords.push({
          x: cx,
          y: plotY + plotH - (pt.sellOutPct / yTopPct) * plotH,
          pct: pt.sellOutPct,
        });
      }
    });

    // Draw Ideal Curve solid smooth line
    const smoothIdeal = buildSmoothPolyline(idealCoords);
    doc.setDrawColor(...CAMEL_RGB);
    doc.setLineWidth(0.75);
    for (let i = 0; i < smoothIdeal.length - 1; i++) {
      doc.line(
        smoothIdeal[i].x,
        smoothIdeal[i].y,
        smoothIdeal[i + 1].x,
        smoothIdeal[i + 1].y,
      );
    }

    // Draw Sell-Out dashed smooth line
    if (sellOutCoords.length > 0) {
      const smoothSellOut = buildSmoothPolyline(sellOutCoords);
      doc.setDrawColor(...SAGE_RGB);
      doc.setLineWidth(0.65);
      doc.setLineDashPattern([1.6, 0.9], 0);
      for (let i = 0; i < smoothSellOut.length - 1; i++) {
        doc.line(
          smoothSellOut[i].x,
          smoothSellOut[i].y,
          smoothSellOut[i + 1].x,
          smoothSellOut[i + 1].y,
        );
      }
      doc.setLineDashPattern([], 0);
    }

    // Draw markers on top of curves
    for (const ic of idealCoords) {
      doc.setFillColor(...CAMEL_RGB);
      doc.circle(ic.x, ic.y, 1.15, 'F');
    }
    for (const sc of sellOutCoords) {
      doc.setFillColor(253, 252, 249);
      doc.setDrawColor(...SAGE_RGB);
      doc.setLineWidth(0.6);
      doc.circle(sc.x, sc.y, 1.15, 'FD');
    }
  }

  // Bottom centered legend matching UI screenshot
  const legY = plotY + plotH + 13.8;
  const legOrderLabel =
    pdfLang === 'en' ? 'Actual Order Curve (%)' : 'Curva Attuale Ordine (%)';
  const legIdealLabel =
    pdfLang === 'en'
      ? 'Luxury Extra-Fine Ideal Curve (%)'
      : 'Curva Ideale Lusso Extra-Fine (%)';
  const legSellOutLabel =
    pdfLang === 'en' ? 'Real Sell-Out Curve (%)' : 'Curva Sell-Out Reale (%)';

  doc.setFont(sans, 'normal');
  doc.setFontSize(6.6);
  const wOrder = 5 + doc.getTextWidth(txt(legOrderLabel));
  const wIdeal = 6.5 + doc.getTextWidth(txt(legIdealLabel));
  const wSell = sizeAnalysis.hasSellOutBenchmark
    ? 6.5 + doc.getTextWidth(txt(legSellOutLabel))
    : 0;
  const gapLeg = 6;
  const totalLegW =
    wOrder +
    gapLeg +
    wIdeal +
    (sizeAnalysis.hasSellOutBenchmark ? gapLeg + wSell : 0);
  let lx = Math.max(18, 105 - totalLegW / 2);

  doc.setFillColor(...NAVY_RGB);
  doc.rect(lx, legY - 2.3, 3.2, 2.6, 'F');
  doc.setTextColor(...NAVY_RGB);
  doc.text(txt(legOrderLabel), lx + 4.4, legY);
  lx += wOrder + gapLeg;

  doc.setDrawColor(...CAMEL_RGB);
  doc.setLineWidth(0.7);
  doc.line(lx, legY - 1.0, lx + 4.8, legY - 1.0);
  doc.setFillColor(...CAMEL_RGB);
  doc.circle(lx + 2.4, legY - 1.0, 0.9, 'F');
  doc.setTextColor(...CAMEL_RGB);
  doc.text(txt(legIdealLabel), lx + 6.0, legY);
  lx += wIdeal + gapLeg;

  if (sizeAnalysis.hasSellOutBenchmark) {
    doc.setDrawColor(...SAGE_RGB);
    doc.setLineWidth(0.7);
    doc.setLineDashPattern([1.2, 0.8], 0);
    doc.line(lx, legY - 1.0, lx + 4.8, legY - 1.0);
    doc.setLineDashPattern([], 0);
    doc.setFillColor(253, 252, 249);
    doc.setDrawColor(...SAGE_RGB);
    doc.setLineWidth(0.5);
    doc.circle(lx + 2.4, legY - 1.0, 0.9, 'FD');
    doc.setTextColor(...SAGE_RGB);
    doc.text(txt(legSellOutLabel), lx + 6.0, legY);
  }

  doc.setLineWidth(0.2);
  y += chartBoxH + 6;

  // 3. Styled Automatic Alerts Cards
  if (sizeAnalysis.alerts.length > 0) {
    y = ensureSpace(y, 22);
    doc.setFont(serif, 'bold');
    doc.setFontSize(11.5);
    doc.setTextColor(...NAVY_RGB);
    doc.text(
      txt(pdfLang === 'en' ? 'Automatic Size Curve Alerts' : 'Alert Automatici Curva Taglie'),
      14,
      y,
    );
    doc.setDrawColor(...CAMEL_RGB);
    doc.line(14, y + 1.5, 196, y + 1.5);
    y += 5.5;

    for (const alert of sizeAnalysis.alerts) {
      const wrapped = doc.splitTextToSize(txt(alert.detail), 174) as string[];
      const cardH = 8 + wrapped.length * 3.8 + 2.5;
      y = ensureSpace(y, cardH + 2);

      const bg: [number, number, number] =
        alert.severity === 'critical'
          ? [254, 242, 242]
          : alert.severity === 'warning'
            ? [255, 249, 237]
            : [239, 249, 243];
      const border: [number, number, number] =
        alert.severity === 'critical'
          ? [252, 165, 165]
          : alert.severity === 'warning'
            ? [252, 211, 77]
            : [134, 239, 172];
      const accent: [number, number, number] =
        alert.severity === 'critical'
          ? [185, 28, 28]
          : alert.severity === 'warning'
            ? [180, 83, 9]
            : [21, 128, 61];
      const sevLabel =
        alert.severity === 'critical'
          ? pdfLang === 'en'
            ? 'CRITICAL'
            : 'CRITICO'
          : alert.severity === 'warning'
            ? pdfLang === 'en'
              ? 'WARNING'
              : 'ATTENZIONE'
            : pdfLang === 'en'
              ? 'OPTIMAL'
              : 'OTTIMALE';

      doc.setFillColor(...bg);
      doc.setDrawColor(...border);
      doc.setLineWidth(0.3);
      doc.rect(14, y, 182, cardH, 'FD');
      doc.setFillColor(...accent);
      doc.rect(14, y, 2, cardH, 'F');

      doc.setFont(sans, 'bold');
      doc.setFontSize(7.8);
      doc.setTextColor(...accent);
      doc.text(txt(`${sevLabel} · ${alert.title}`), 18.5, y + 5.2);
      doc.setFont(sans, 'normal');
      doc.setFontSize(7.3);
      doc.setTextColor(...ESPRESSO_RGB);
      doc.text(wrapped, 18.5, y + 9.5);
      y += cardH + 2.5;
    }
    y += 3;
  }

  // 4. Numeric Per-Size Breakdown Table
  y = ensureSpace(y, 36);
  doc.setFont(serif, 'bold');
  doc.setFontSize(11.5);
  doc.setTextColor(...NAVY_RGB);
  doc.text(
    txt(pdfLang === 'en' ? 'Per-Size Numeric Breakdown' : 'Dettaglio Numerico per Taglia'),
    14,
    y,
  );
  doc.setDrawColor(...CAMEL_RGB);
  doc.line(14, y + 1.5, 196, y + 1.5);
  y += 6;

  doc.setFont(sans, 'bold');
  doc.setFontSize(7.5);
  doc.setTextColor(...CAMEL_RGB);
  const sCols = sizeAnalysis.hasSellOutBenchmark
    ? [14, 62, 88, 114, 142, 168, 196]
    : [14, 68, 98, 130, 162, 196];
  doc.text(pdfLang === 'en' ? 'SIZE' : 'TAGLIA', sCols[0], y);
  doc.text(pdfLang === 'en' ? 'UNITS' : 'PEZZI', sCols[1], y, {align: 'right'});
  doc.text(pdfLang === 'en' ? 'ORDER %' : 'ORDINE %', sCols[2], y, {align: 'right'});
  doc.text(pdfLang === 'en' ? 'IDEAL %' : 'IDEALE %', sCols[3], y, {align: 'right'});
  if (sizeAnalysis.hasSellOutBenchmark) {
    doc.text('SELL-OUT %', sCols[4], y, {align: 'right'});
    doc.text('BENCH %', sCols[5], y, {align: 'right'});
    doc.text('DELTA (pp)', sCols[6], y, {align: 'right'});
  } else {
    doc.text('BENCHMARK %', sCols[4], y, {align: 'right'});
    doc.text('DELTA (pp)', sCols[5], y, {align: 'right'});
  }
  y += 5;

  doc.setFontSize(8);
  for (const pt of sizeAnalysis.points) {
    y = ensureSpace(y, 5.5);
    const isCore = pt.size === '46';
    if (isCore) {
      doc.setFillColor(250, 245, 235);
      doc.rect(14, y - 3.6, 182, 5, 'F');
    }
    doc.setFont(sans, isCore ? 'bold' : 'normal');
    doc.setTextColor(...NAVY_RGB);
    doc.text(
      txt(`${pdfLang === 'en' ? 'Size' : 'Taglia'} ${pt.sizeLabel}${isCore ? ' · CORE' : ''}`),
      sCols[0],
      y,
    );
    doc.setTextColor(...ESPRESSO_RGB);
    doc.text(pt.actualUnits.toLocaleString('it-IT'), sCols[1], y, {align: 'right'});
    doc.text(`${pt.actualPct.toFixed(1)}%`, sCols[2], y, {align: 'right'});
    doc.text(`${pt.idealPct.toFixed(1)}%`, sCols[3], y, {align: 'right'});
    if (sizeAnalysis.hasSellOutBenchmark) {
      doc.setTextColor(...SAGE_RGB);
      doc.text(pt.sellOutPct !== null ? `${pt.sellOutPct.toFixed(1)}%` : '-', sCols[4], y, {
        align: 'right',
      });
      doc.setTextColor(...MUTED_RGB);
      doc.text(`${pt.activeBenchmarkPct.toFixed(1)}%`, sCols[5], y, {align: 'right'});
    } else {
      doc.setTextColor(...MUTED_RGB);
      doc.text(`${pt.activeBenchmarkPct.toFixed(1)}%`, sCols[4], y, {align: 'right'});
    }
    const deltaCol = sizeAnalysis.hasSellOutBenchmark ? sCols[6] : sCols[5];
    const deltaRgb =
      pt.deltaPct <= -2 ? MISSING_RED_RGB : pt.deltaPct >= 2 ? GOLD_RGB : MATCHED_GREEN_RGB;
    doc.setFont(sans, 'bold');
    doc.setTextColor(...deltaRgb);
    doc.text(`${pt.deltaPct > 0 ? '+' : ''}${pt.deltaPct.toFixed(1)} pt`, deltaCol, y, {
      align: 'right',
    });
    y += 5.1;
  }

  if (sizeAnalysis.points.length > 0) {
    const sumActualPct = sizeAnalysis.points.reduce((s, p) => s + p.actualPct, 0);
    const sumIdealPct = sizeAnalysis.points.reduce((s, p) => s + p.idealPct, 0);
    const sumSellOutPct = sizeAnalysis.hasSellOutBenchmark
      ? sizeAnalysis.points.reduce((s, p) => s + (p.sellOutPct ?? 0), 0)
      : null;
    const sumBenchPct = sizeAnalysis.points.reduce((s, p) => s + p.activeBenchmarkPct, 0);
    const netDeltaPct = Number((sumActualPct - sumBenchPct).toFixed(1));

    y = ensureSpace(y, 6.2);
    doc.setDrawColor(...CAMEL_RGB);
    doc.setLineWidth(0.35);
    doc.line(14, y - 3.6, 196, y - 3.6);
    doc.setFillColor(237, 227, 210);
    doc.rect(14, y - 3.4, 182, 5.2, 'F');
    doc.setFont(sans, 'bold');
    doc.setFontSize(8);
    doc.setTextColor(...NAVY_RGB);
    doc.text(pdfLang === 'en' ? 'TOTAL' : 'TOTALE', sCols[0] + 1.5, y);
    doc.text(sizeAnalysis.totalUnits.toLocaleString('it-IT'), sCols[1], y, {align: 'right'});
    doc.text(`${sumActualPct.toFixed(1)}%`, sCols[2], y, {align: 'right'});
    doc.text(`${sumIdealPct.toFixed(1)}%`, sCols[3], y, {align: 'right'});
    if (sizeAnalysis.hasSellOutBenchmark) {
      doc.setTextColor(...SAGE_RGB);
      doc.text(sumSellOutPct !== null ? `${sumSellOutPct.toFixed(1)}%` : '-', sCols[4], y, {
        align: 'right',
      });
      doc.setTextColor(...NAVY_RGB);
      doc.text(`${sumBenchPct.toFixed(1)}%`, sCols[5], y, {align: 'right'});
    } else {
      doc.text(`${sumBenchPct.toFixed(1)}%`, sCols[4], y, {align: 'right'});
    }
    const deltaCol = sizeAnalysis.hasSellOutBenchmark ? sCols[6] : sCols[5];
    doc.text(
      `${netDeltaPct > 0 ? '+' : ''}${netDeltaPct.toFixed(1)} pt`,
      deltaCol - 0.8,
      y,
      {align: 'right'},
    );
    y += 5.5;
  }

  if (
    reconciliation &&
    (reconciliation.reportAExcludedAccessoriesUnits > 0 ||
      Math.abs(reconciliation.reportAExcludedAccessoriesValue) >= 0.01)
  ) {
    const totalOrderA =
      sizeAnalysis.totalUnits + reconciliation.reportAExcludedAccessoriesUnits;
    const totalValA =
      sizeAnalysis.totalValue + reconciliation.reportAExcludedAccessoriesValue;
    const reconNote =
      pdfLang === 'en'
        ? `Report A Reconciliation: Sized garments ${sizeAnalysis.totalUnits.toLocaleString('it-IT')} pcs (EUR ${Math.round(sizeAnalysis.totalValue).toLocaleString('it-IT')}) + Unsized / Accessories excluded ${reconciliation.reportAExcludedAccessoriesUnits.toLocaleString('it-IT')} pcs (EUR ${Math.round(reconciliation.reportAExcludedAccessoriesValue).toLocaleString('it-IT')}) = Full Order ${totalOrderA.toLocaleString('it-IT')} pcs (EUR ${Math.round(totalValA).toLocaleString('it-IT')})`
        : `Riconciliazione Report A: Capi in curva taglie ${sizeAnalysis.totalUnits.toLocaleString('it-IT')} pz (EUR ${Math.round(sizeAnalysis.totalValue).toLocaleString('it-IT')}) + Accessori / Taglia Unica esclusi ${reconciliation.reportAExcludedAccessoriesUnits.toLocaleString('it-IT')} pz (EUR ${Math.round(reconciliation.reportAExcludedAccessoriesValue).toLocaleString('it-IT')}) = Totale ordine ${totalOrderA.toLocaleString('it-IT')} pz (EUR ${Math.round(totalValA).toLocaleString('it-IT')})`;
    doc.setFont(sans, 'normal');
    doc.setFontSize(6.8);
    const reconLines = doc.splitTextToSize(txt(reconNote), 176) as string[];
    const boxH = Math.max(7.2, 3.2 + reconLines.length * 3.6);
    y = ensureSpace(y, boxH + 3);
    doc.setFillColor(248, 244, 236);
    doc.setDrawColor(...CAMEL_RGB);
    doc.setLineWidth(0.25);
    doc.rect(14, y, 182, boxH, 'FD');
    doc.setTextColor(...NAVY_RGB);
    doc.text(reconLines, 16.5, y + 4.4);
    y += boxH + 2.5;
  }

  return y;
}

function renderPmActiveColors(opts: {
  doc: jsPDF;
  y: number;
  sectionHeading: string;
  marketLabel: string;
  pdfLang: 'it' | 'en';
  colorAnalysis: ColorMatrixAnalysis;
  colorViewMode?: 'blocks' | 'codes';
  colorClassFilter?: string;
  colorSearch?: string;
  clusterChartMetric?: 'value' | 'units';
  clusterChartColorMode?: 'cluster' | 'variant';
  selectedColorCluster?: string;
  checkSpace?: (currY: number, needed: number) => number;
  fonts?: {sans: string; serif: string; isUnicode?: boolean};
  sectionTitle?: string;
}): number {
  const {
    doc,
    sectionHeading,
    marketLabel,
    pdfLang,
    colorAnalysis,
    colorViewMode = 'blocks',
    colorClassFilter = 'all',
    colorSearch = '',
    clusterChartMetric = 'value',
    clusterChartColorMode = 'cluster',
    selectedColorCluster = 'all',
  } = opts;
  const sans = opts.fonts?.sans ?? 'helvetica';
  const serif = opts.fonts?.serif ?? 'times';
  const isUnicode = Boolean(opts.fonts?.isUnicode);
  const txt = (s: string) => (isUnicode ? String(s ?? '') : pdfSafe(s));
  const ensureSpace = (currY: number, needed: number): number =>
    opts.checkSpace
      ? opts.checkSpace(currY, needed)
      : ensurePmActiveSpace(doc, currY, needed, sectionHeading, marketLabel, pdfLang);

  let y = opts.y;

  if (opts.sectionTitle) {
    y = ensureSpace(y, 32);
    doc.setFont(serif, 'bold');
    doc.setFontSize(11.5);
    doc.setTextColor(...NAVY_RGB);
    doc.text(txt(opts.sectionTitle), 14, y);
    doc.setDrawColor(...CAMEL_RGB);
    doc.setLineWidth(0.35);
    doc.line(14, y + 1.6, 196, y + 1.6);
    y += 6.2;
  }

  // 1. Traffic Light Diagnosis Banner
  const tlStatus = colorAnalysis.trafficLight.status;
  const tlBg: [number, number, number] =
    tlStatus === 'green'
      ? [239, 249, 243]
      : tlStatus === 'red'
        ? [254, 242, 242]
        : [255, 249, 237];
  const tlBorder: [number, number, number] =
    tlStatus === 'green'
      ? [134, 239, 172]
      : tlStatus === 'red'
        ? [252, 165, 165]
        : [252, 211, 77];
  const tlAccent: [number, number, number] =
    tlStatus === 'green'
      ? [21, 128, 61]
      : tlStatus === 'red'
        ? [185, 28, 28]
        : [180, 83, 9];

  const hintText =
    pdfLang === 'en'
      ? 'Recommended luxury balance: 65-75% Standard / 25-35% Fashion (excl. Block 9 Metals).'
      : 'Target lusso consigliato: 65-75% Standard / 25-35% Fashion (escl. Blocco 9 Metalli).';
  const tlLabelLines = doc.splitTextToSize(
    txt(`${pdfLang === 'en' ? 'Color Traffic Light: ' : 'Semaforo Cromatico: '}${colorAnalysis.trafficLight.label}`),
    122,
  ) as string[];
  const tlSummaryLines = doc.splitTextToSize(
    txt(`${colorAnalysis.trafficLight.summary} ${hintText}`),
    122,
  ) as string[];
  const bannerH = Math.max(22, 8 + tlLabelLines.length * 4.2 + tlSummaryLines.length * 3.8);

  doc.setFillColor(...tlBg);
  doc.setDrawColor(...tlBorder);
  doc.setLineWidth(0.35);
  doc.rect(14, y, 182, bannerH, 'FD');
  doc.setFillColor(...tlAccent);
  doc.rect(14, y, 2.2, bannerH, 'F');
  doc.circle(20, y + 5.3, 1.5, 'F');

  doc.setFont(sans, 'bold');
  doc.setFontSize(8.5);
  doc.setTextColor(...tlAccent);
  doc.text(tlLabelLines, 23.5, y + 6.2);
  doc.setFont(sans, 'normal');
  doc.setFontSize(7.4);
  doc.setTextColor(...ESPRESSO_RGB);
  doc.text(tlSummaryLines, 23.5, y + 6.2 + tlLabelLines.length * 4.2);

  // Right KPI block inside banner
  doc.setFont(sans, 'bold');
  doc.setFontSize(6.4);
  doc.setTextColor(...MUTED_RGB);
  doc.text('STANDARD', 166, y + 6.2, {align: 'right'});
  doc.text('FASHION', 192, y + 6.2, {align: 'right'});
  doc.setFont(serif, 'bold');
  doc.setFontSize(14);
  doc.setTextColor(...NAVY_RGB);
  doc.text(`${colorAnalysis.carryOverPct.toFixed(1)}%`, 166, y + 13.2, {align: 'right'});
  doc.setTextColor(...GOLD_RGB);
  doc.text(`${colorAnalysis.fashionPct.toFixed(1)}%`, 192, y + 13.2, {align: 'right'});
  y += bannerH + 4;

  // 2. Blocco 9 + Unclassified Strip
  doc.setFillColor(...CARD_BG_RGB);
  doc.setDrawColor(...SOFT_BORDER_RGB);
  doc.setLineWidth(0.25);
  doc.rect(14, y, 182, 9.5, 'FD');
  doc.setFillColor(...CAMEL_RGB);
  doc.rect(17.5, y + 3.2, 2.8, 2.8, 'F');
  doc.setFont(sans, 'bold');
  doc.setFontSize(7.2);
  doc.setTextColor(...NAVY_RGB);
  const b9Text =
    pdfLang === 'en'
      ? `Block 9 (Metals/Acc. - excl. %): ${colorAnalysis.metalSummary.units.toLocaleString('en-US')} pcs · EUR ${Math.round(colorAnalysis.metalSummary.value).toLocaleString('en-US')} (${colorAnalysis.metalSummary.colorCount} codes)`
      : `Blocco 9 (Metalli/Acc. - escl. %): ${colorAnalysis.metalSummary.units.toLocaleString('it-IT')} pz · EUR ${Math.round(colorAnalysis.metalSummary.value).toLocaleString('it-IT')} (${colorAnalysis.metalSummary.colorCount} codici)`;
  doc.text(txt(b9Text), 22, y + 5.8);

  if (colorAnalysis.unclassifiedSummary.colorCount > 0) {
    doc.setFont(sans, 'bold');
    doc.setFontSize(7);
    doc.setTextColor(180, 83, 9);
    const uncText =
      pdfLang === 'en'
        ? `To Classify: ${colorAnalysis.unclassifiedSummary.colorCount} codes (EUR ${Math.round(colorAnalysis.unclassifiedSummary.value).toLocaleString('en-US')})`
        : `Da Classificare: ${colorAnalysis.unclassifiedSummary.colorCount} cod. (EUR ${Math.round(colorAnalysis.unclassifiedSummary.value).toLocaleString('it-IT')})`;
    doc.text(txt(uncText), 192, y + 5.8, {align: 'right'});
  }
  y += 14;

  // 3a. Top Compact Full-Width Card: Textile Split Donut (Standard vs Fashion)
  y = ensureSpace(y, 44);
  const donutCardH = 40;
  doc.setFillColor(253, 252, 249);
  doc.setDrawColor(...SOFT_BORDER_RGB);
  doc.rect(14, y, 182, donutCardH, 'FD');

  const donutCx = 38;
  const donutCy = y + 20;
  if (colorAnalysis.textileBudget > 0) {
    const carryDeg = (colorAnalysis.carryOverPct / 100) * 360;
    const startDeg = -90;
    if (carryDeg > 0.5) {
      drawPdfDonutSector(doc, donutCx, donutCy, 7.6, 13.8, startDeg, startDeg + carryDeg, NAVY_RGB);
    }
    if (360 - carryDeg > 0.5) {
      drawPdfDonutSector(doc, donutCx, donutCy, 7.6, 13.8, startDeg + carryDeg, startDeg + 360, CAMEL_RGB);
    }
    doc.setFillColor(253, 252, 249);
    doc.circle(donutCx, donutCy, 7.4, 'F');
    doc.setFont(serif, 'bold');
    doc.setFontSize(8);
    doc.setTextColor(...NAVY_RGB);
    doc.text(`${colorAnalysis.carryOverPct.toFixed(0)}%`, donutCx, donutCy - 0.5, {align: 'center'});
    doc.setFont(sans, 'normal');
    doc.setFontSize(5.6);
    doc.setTextColor(...GOLD_RGB);
    doc.text(`vs ${colorAnalysis.fashionPct.toFixed(0)}%`, donutCx, donutCy + 2.8, {align: 'center'});
  }

  doc.setFont(serif, 'bold');
  doc.setFontSize(10.5);
  doc.setTextColor(...NAVY_RGB);
  doc.text(
    txt(pdfLang === 'en' ? 'Textile Split: Standard vs Fashion' : 'Mix Tessile: Standard vs Fashion'),
    62,
    y + 8,
  );
  doc.setFont(sans, 'normal');
  doc.setFontSize(7.2);
  doc.setTextColor(...MUTED_RGB);
  doc.text(
    txt(
      `${pdfLang === 'en' ? 'Textile base (Blocks 1-8)' : 'Base tessile (Blocchi 1-8)'}: EUR ${Math.round(colorAnalysis.textileBudget).toLocaleString('it-IT')} · ${colorAnalysis.textileUnits.toLocaleString('it-IT')} pz`,
    ),
    62,
    y + 13,
  );

  // Two side-by-side summary metrics inside Donut card
  doc.setDrawColor(...SOFT_BORDER_RGB);
  doc.line(62, y + 17.5, 191, y + 17.5);
  doc.setFillColor(...NAVY_RGB);
  doc.rect(62, y + 21.5, 2.8, 2.8, 'F');
  doc.setFont(sans, 'bold');
  doc.setFontSize(7.4);
  doc.setTextColor(...NAVY_RGB);
  doc.text(`Standard (${colorAnalysis.carryOverPct.toFixed(1)}%)`, 66.5, y + 24);
  doc.setFont(sans, 'normal');
  doc.setFontSize(7);
  doc.setTextColor(...ESPRESSO_RGB);
  doc.text(
    `EUR ${Math.round(colorAnalysis.carryOverBudget).toLocaleString('it-IT')} · ${colorAnalysis.carryOverUnits.toLocaleString('it-IT')} pz`,
    66.5,
    y + 29,
  );

  doc.setFillColor(...CAMEL_RGB);
  doc.rect(128, y + 21.5, 2.8, 2.8, 'F');
  doc.setFont(sans, 'bold');
  doc.setFontSize(7.4);
  doc.setTextColor(...GOLD_RGB);
  doc.text(`Fashion (${colorAnalysis.fashionPct.toFixed(1)}%)`, 132.5, y + 24);
  doc.setFont(sans, 'normal');
  doc.setFontSize(7);
  doc.setTextColor(...ESPRESSO_RGB);
  doc.text(
    `EUR ${Math.round(colorAnalysis.fashionBudget).toLocaleString('it-IT')} · ${colorAnalysis.fashionUnits.toLocaleString('it-IT')} pz`,
    132.5,
    y + 29,
  );
  y += donutCardH + 5;

  // 3b. Side-by-Side Pair: Left = Budget per Macro-Blocco, Right = Venduto Prezzo Pieno per Macro-Blocco (%)
  y = ensureSpace(y, 80);
  const pairH = 76;
  const colBoxW = 89;
  const leftBoxX = 14;
  const rightBoxX = 107;

  // Left Box: Budget per Macro-Blocco
  doc.setFillColor(253, 252, 249);
  doc.setDrawColor(...SOFT_BORDER_RGB);
  doc.rect(leftBoxX, y, colBoxW, pairH, 'FD');

  doc.setFont(serif, 'bold');
  doc.setFontSize(10);
  doc.setTextColor(...NAVY_RGB);
  const stackedTitle =
    colorViewMode === 'blocks'
      ? pdfLang === 'en'
        ? 'Budget by Macro-Block'
        : 'Budget per Macro-Blocco'
      : pdfLang === 'en'
        ? 'Budget by Color Family'
        : 'Budget per Gruppo Cromatico';
  doc.text(txt(stackedTitle), leftBoxX + 3, y + 5.8);
  doc.setFont(sans, 'normal');
  doc.setFontSize(6);
  doc.setTextColor(...MUTED_RGB);
  doc.text(
    txt(
      colorViewMode === 'blocks'
        ? pdfLang === 'en'
          ? 'Real swatch fills · Standard + Fashion stack'
          : 'Colori reali · Standard + Fashion sovrapposti'
        : 'Standard (Navy) + Fashion (Camel)',
    ),
    leftBoxX + 3,
    y + 9.6,
  );

  const stackedRaw =
    colorViewMode === 'blocks'
      ? colorAnalysis.stackedByBlock
      : colorAnalysis.stackedByGroup;
  const sPlotX = leftBoxX + 10.5;
  const sPlotY = y + 14.5;
  const sPlotW = colBoxW - 13.5;
  const sPlotH = 42;
  const maxStackEur = Math.max(
    1000,
    ...stackedRaw.map((item) => item.carryOverBudget + item.fashionBudget),
  );
  const niceStackMax = Math.ceil(maxStackEur / 2000) * 2000;

  doc.setFont(sans, 'normal');
  doc.setFontSize(5.5);
  for (let step = 0; step <= 4; step++) {
    const val = (niceStackMax * step) / 4;
    const gy = sPlotY + sPlotH - (step / 4) * sPlotH;
    if (step === 0) {
      doc.setDrawColor(...CAMEL_RGB);
      doc.setLineWidth(0.3);
      doc.line(sPlotX, gy, sPlotX + sPlotW, gy);
    } else {
      doc.setDrawColor(225, 217, 204);
      doc.setLineWidth(0.2);
      doc.setLineDashPattern([1, 1], 0);
      doc.line(sPlotX, gy, sPlotX + sPlotW, gy);
      doc.setLineDashPattern([], 0);
    }
    doc.setTextColor(...MUTED_RGB);
    const yTickLbl =
      val >= 1000
        ? `${(val / 1000).toFixed(val % 1000 === 0 ? 0 : 1)}k`
        : `${Math.round(val)}`;
    doc.text(yTickLbl, sPlotX - 1.2, gy + 1.5, {align: 'right'});
  }

  if (stackedRaw.length > 0) {
    const slotW = sPlotW / stackedRaw.length;
    const colW = Math.min(7.5, slotW * 0.62);
    stackedRaw.forEach((item, idx) => {
      const cx = sPlotX + (idx + 0.5) * slotW;
      const totalVal = item.carryOverBudget + item.fashionBudget;
      const carryH = (item.carryOverBudget / niceStackMax) * sPlotH;
      const fashH = (item.fashionBudget / niceStackMax) * sPlotH;
      const swatchStr =
        'swatchHex' in item && typeof item.swatchHex === 'string'
          ? item.swatchHex
          : '';

      const baseRgb =
        colorViewMode === 'blocks' && swatchStr
          ? hexToRgb(swatchStr)
          : NAVY_RGB;
      const topRgb =
        colorViewMode === 'blocks' && swatchStr
          ? item.carryOverBudget > 0
            ? tintRgb(baseRgb, 0.35)
            : baseRgb
          : CAMEL_RGB;

      if (carryH > 0.3) {
        doc.setFillColor(...baseRgb);
        doc.setDrawColor(168, 159, 145);
        doc.setLineWidth(0.2);
        doc.rect(cx - colW / 2, sPlotY + sPlotH - carryH, colW, carryH, 'FD');
      }
      if (fashH > 0.3) {
        doc.setFillColor(...topRgb);
        doc.setDrawColor(168, 159, 145);
        doc.setLineWidth(0.2);
        doc.rect(
          cx - colW / 2,
          sPlotY + sPlotH - carryH - fashH,
          colW,
          fashH,
          'FD',
        );
      }

      if (totalVal > 0) {
        const totH = carryH + fashH;
        doc.setFont(sans, 'bold');
        doc.setFontSize(5);
        doc.setTextColor(...ESPRESSO_RGB);
        const lbl = totalVal >= 1000 ? `${(totalVal / 1000).toFixed(1)}k` : `${Math.round(totalVal)}`;
        doc.text(lbl, cx, Math.max(sPlotY + 2, sPlotY + sPlotH - totH - 1.2), {
          align: 'center',
        });
      }

      doc.setFont(sans, 'normal');
      doc.setFontSize(5.1);
      doc.setTextColor(...ESPRESSO_RGB);
      const shortLbl = txt(item.group).replace(/^B\d+\s*·\s*/i, '').slice(0, 7);
      doc.text(shortLbl, cx, sPlotY + sPlotH + 4, {align: 'center'});
    });
  }

  // Left box footer TOTALE
  doc.setFillColor(237, 227, 210);
  doc.rect(leftBoxX + 0.3, y + pairH - 6.8, colBoxW - 0.6, 6.5, 'F');
  doc.setFont(sans, 'bold');
  doc.setFontSize(6.2);
  doc.setTextColor(...NAVY_RGB);
  doc.text(pdfLang === 'en' ? 'TOTAL TEXTILE' : 'TOTALE TESSILE', leftBoxX + 3, y + pairH - 2.6);
  doc.text(
    txt(`EUR ${Math.round(colorAnalysis.textileBudget).toLocaleString('it-IT')} (${colorAnalysis.textileUnits} pz)`),
    leftBoxX + colBoxW - 3,
    y + pairH - 2.6,
    {align: 'right'},
  );

  // Right Box: Venduto a Prezzo Pieno per Macro-Blocco (%)
  doc.setFillColor(253, 252, 249);
  doc.setDrawColor(...SOFT_BORDER_RGB);
  doc.setLineWidth(0.2);
  doc.rect(rightBoxX, y, colBoxW, pairH, 'FD');

  doc.setFont(serif, 'bold');
  doc.setFontSize(10);
  doc.setTextColor(...NAVY_RGB);
  doc.text(
    txt(
      pdfLang === 'en'
        ? 'Full-Price Sell-Out by Macro-Block'
        : 'Venduto Prezzo Pieno per Macro-Blocco',
    ),
    rightBoxX + 3,
    y + 5.8,
  );
  doc.setFont(sans, 'normal');
  doc.setFontSize(6);
  doc.setTextColor(...MUTED_RGB);
  doc.text(
    txt(
      pdfLang === 'en'
        ? '% full-price sold vs purchased (e.g. 5/10 = 50%)'
        : '% venduto a prezzo pieno su acquistato (es. 5/10 = 50%)',
    ),
    rightBoxX + 3,
    y + 9.6,
  );

  const soPlotX = rightBoxX + 10.5;
  const soPlotY = y + 14.5;
  const soPlotW = colBoxW - 13.5;
  const soPlotH = 42;

  if (!colorAnalysis.hasSellOutData || colorAnalysis.sellOutByBlock.length === 0) {
    doc.setFont(sans, 'normal');
    doc.setFontSize(7);
    doc.setTextColor(...MUTED_RGB);
    const emptyMsg = doc.splitTextToSize(
      txt(
        pdfLang === 'en'
          ? 'Upload a Sell-Out file to inspect full-price sell-out % by macro-color.'
          : 'Carica un file Sell-Out per visualizzare la % venduta a prezzo pieno per macro colore.',
      ),
      colBoxW - 12,
    ) as string[];
    doc.text(emptyMsg, rightBoxX + 6, y + 34);
  } else {
    doc.setFont(sans, 'normal');
    doc.setFontSize(5.5);
    for (let step = 0; step <= 4; step++) {
      const pctTick = step * 25;
      const gy = soPlotY + soPlotH - (step / 4) * soPlotH;
      if (step === 0) {
        doc.setDrawColor(...CAMEL_RGB);
        doc.setLineWidth(0.3);
        doc.line(soPlotX, gy, soPlotX + soPlotW, gy);
      } else {
        doc.setDrawColor(225, 217, 204);
        doc.setLineWidth(0.2);
        doc.setLineDashPattern([1, 1], 0);
        doc.line(soPlotX, gy, soPlotX + soPlotW, gy);
        doc.setLineDashPattern([], 0);
      }
      doc.setTextColor(...MUTED_RGB);
      doc.text(`${pctTick}%`, soPlotX - 1.2, gy + 1.5, {align: 'right'});
    }

    const soItems = colorAnalysis.sellOutByBlock;
    const slotW = soPlotW / soItems.length;
    const colW = Math.min(7.5, slotW * 0.62);
    soItems.forEach((item, idx) => {
      const cx = soPlotX + (idx + 0.5) * slotW;
      const clampedPct = Math.max(0, Math.min(100, item.sellOutPct));
      const bh = (clampedPct / 100) * soPlotH;
      const barRgb = hexToRgb(item.swatchHex);

      if (bh > 0.3) {
        doc.setFillColor(...barRgb);
        doc.setDrawColor(168, 159, 145);
        doc.setLineWidth(0.2);
        doc.rect(cx - colW / 2, soPlotY + soPlotH - bh, colW, bh, 'FD');
      }

      doc.setFont(sans, 'bold');
      doc.setFontSize(5);
      doc.setTextColor(...SAGE_RGB);
      doc.text(
        `${item.sellOutPct.toFixed(0)}%`,
        cx,
        Math.max(soPlotY + 2, soPlotY + soPlotH - bh - 1.2),
        {align: 'center'},
      );

      doc.setFont(sans, 'normal');
      doc.setFontSize(5.1);
      doc.setTextColor(...ESPRESSO_RGB);
      const shortLbl = txt(item.group).replace(/^B\d+\s*·\s*/i, '').slice(0, 7);
      doc.text(shortLbl, cx, soPlotY + soPlotH + 4, {align: 'center'});
    });
  }

  // Right box footer TOTALE
  doc.setFillColor(237, 227, 210);
  doc.rect(rightBoxX + 0.3, y + pairH - 6.8, colBoxW - 0.6, 6.5, 'F');
  doc.setFont(sans, 'bold');
  doc.setFontSize(6.2);
  doc.setTextColor(...NAVY_RGB);
  doc.text(pdfLang === 'en' ? 'TOTAL FULL-PRICE' : 'TOTALE P. PIENO', rightBoxX + 3, y + pairH - 2.6);
  doc.setTextColor(...SAGE_RGB);
  doc.text(
    txt(
      colorAnalysis.hasSellOutData && colorAnalysis.totalSellOutFullPricePct !== null
        ? `${colorAnalysis.totalSellOutFullPricePct.toFixed(1)}% (${colorAnalysis.totalSellOutSoldFullPrice}/${colorAnalysis.totalSellOutPurchased} pz)`
        : '-',
    ),
    rightBoxX + colBoxW - 3,
    y + pairH - 2.6,
    {align: 'right'},
  );

  doc.setLineWidth(0.2);
  y += pairH + 6;

  // 4. Full-Width Clustered Color Distribution Bar Chart (every color variant with true swatch fills)
  const clusterEntries = colorAnalysis.clusteredEntries.filter((e) => {
    if (selectedColorCluster !== 'all' && e.macroBlockId !== selectedColorCluster) {
      return false;
    }
    return clusterChartMetric === 'value' ? e.value > 0 : e.units > 0;
  });

  if (clusterEntries.length > 0) {
    y = ensureSpace(y, 26);
    doc.setFont(serif, 'bold');
    doc.setFontSize(11.5);
    doc.setTextColor(...NAVY_RGB);
    const metricLabel =
      clusterChartMetric === 'value'
        ? 'Budget Wholesale (EUR)'
        : pdfLang === 'en'
          ? 'Units Ordered (pcs)'
          : 'Quantita (pezzi)';
    const modeLabel =
      clusterChartColorMode === 'cluster'
        ? pdfLang === 'en'
          ? 'Macro-Cluster Color'
          : 'Colore Macro-Cluster'
        : pdfLang === 'en'
          ? 'Single Variant Color'
          : 'Colore Variante Singola';
    doc.text(
      txt(
        pdfLang === 'en'
          ? `Detailed Color Distribution (${clusterEntries.length}) - ${metricLabel}`
          : `Distribuzione Cromatica Dettagliata (${clusterEntries.length}) - ${metricLabel}`,
      ),
      14,
      y,
    );
    doc.setFont(sans, 'normal');
    doc.setFontSize(6.8);
    doc.setTextColor(...MUTED_RGB);
    doc.text(txt(modeLabel), 196, y, {align: 'right'});
    doc.setDrawColor(...CAMEL_RGB);
    doc.line(14, y + 1.5, 196, y + 1.5);
    y += 5.5;

    const maxMetric = Math.max(
      1,
      ...clusterEntries.map((e) => (clusterChartMetric === 'value' ? e.value : e.units)),
    );
    const barTrackX = 76;
    const barTrackMaxW = 80;

    for (const entry of clusterEntries) {
      y = ensureSpace(y, 5.4);
      const hex =
        clusterChartColorMode === 'cluster' ? entry.clusterSwatchHex : entry.swatchHex;
      const barRgb = hexToRgb(hex);

      // Swatch box
      doc.setFillColor(...barRgb);
      doc.setDrawColor(168, 159, 145);
      doc.setLineWidth(0.2);
      doc.rect(14, y - 2.9, 3.2, 3.2, 'FD');

      // Color label
      doc.setFont(sans, 'normal');
      doc.setFontSize(6.9);
      doc.setTextColor(...ESPRESSO_RGB);
      doc.text(txt(entry.colorName).slice(0, 28), 18.8, y);

      // Background subtle track
      doc.setFillColor(244, 240, 234);
      doc.rect(barTrackX, y - 2.9, barTrackMaxW, 3.2, 'F');

      const val = clusterChartMetric === 'value' ? entry.value : entry.units;
      const bw = Math.max(0.8, (val / maxMetric) * barTrackMaxW);
      doc.setFillColor(...barRgb);
      doc.setDrawColor(150, 142, 130);
      doc.rect(barTrackX, y - 2.9, bw, 3.2, 'FD');

      // Metric value right-aligned
      doc.setFont(sans, 'bold');
      doc.setFontSize(6.6);
      doc.setTextColor(...NAVY_RGB);
      const valStr =
        clusterChartMetric === 'value'
          ? `EUR ${Math.round(entry.value).toLocaleString('it-IT')} (${entry.budgetSharePct.toFixed(1)}%)`
          : `${entry.units.toLocaleString('it-IT')} pz (${entry.budgetSharePct.toFixed(1)}%)`;
      doc.text(txt(valStr), 196, y, {align: 'right'});
      y += 4.7;
    }

    if (clusterEntries.length > 0) {
      const distUnits = clusterEntries.reduce((s, e) => s + e.units, 0);
      const distValue = clusterEntries.reduce((s, e) => s + e.value, 0);
      const distSharePct = clusterEntries.reduce(
        (s, e) => s + (e.classification === 'metal' ? 0 : e.budgetSharePct),
        0,
      );
      y = ensureSpace(y, 5.5);
      doc.setFillColor(237, 227, 210);
      doc.rect(14, y - 3.1, 182, 4.8, 'F');
      doc.setFont(sans, 'bold');
      doc.setFontSize(7.1);
      doc.setTextColor(...NAVY_RGB);
      doc.text(
        pdfLang === 'en'
          ? `TOTAL DISTRIBUTION (${clusterEntries.length} variants)`
          : `TOTALE DISTRIBUZIONE (${clusterEntries.length} varianti)`,
        15.5,
        y,
      );
      doc.text(
        txt(
          clusterChartMetric === 'value'
            ? `EUR ${Math.round(distValue).toLocaleString('it-IT')} · ${distUnits.toLocaleString('it-IT')} pz (${distSharePct.toFixed(1)}%)`
            : `${distUnits.toLocaleString('it-IT')} pz · EUR ${Math.round(distValue).toLocaleString('it-IT')} (${distSharePct.toFixed(1)}%)`,
        ),
        195,
        y,
        {align: 'right'},
      );
      y += 5;
    }
    y += 4;
  }

  // 5. Integral Tables (Macro-Blocks Summary + Full Expanded Color Breakdown OR Single Codes)
  const q = colorSearch.trim().toLowerCase();
  if (colorViewMode === 'codes') {
    const filteredCodes = colorAnalysis.entries.filter((c) => {
      if (colorClassFilter !== 'all' && c.classification !== colorClassFilter) return false;
      if (!q) return true;
      return (
        c.colorName.toLowerCase().includes(q) ||
        c.colorCode.toLowerCase().includes(q) ||
        c.macroBlockTitle.toLowerCase().includes(q) ||
        c.normalizedPrimary.toLowerCase().includes(q)
      );
    });
    const hasSellOut = filteredCodes.some((c) => c.sellThroughPct !== undefined);

    y = ensureSpace(y, 22);
    doc.setFont(serif, 'bold');
    doc.setFontSize(11.5);
    doc.setTextColor(...NAVY_RGB);
    doc.text(
      txt(
        pdfLang === 'en'
          ? `Single Color Codes Matrix (${filteredCodes.length})`
          : `Matrice Codici Colore Singoli (${filteredCodes.length})`,
      ),
      14,
      y,
    );
    doc.setDrawColor(...CAMEL_RGB);
    doc.line(14, y + 1.5, 196, y + 1.5);
    y += 5.8;

    doc.setFont(sans, 'bold');
    doc.setFontSize(6.8);
    doc.setTextColor(...CAMEL_RGB);
    doc.text('COLOR CODE (JOOR)', 14, y);
    doc.text('MACRO-BLOCK', 64, y);
    doc.text(pdfLang === 'en' ? 'PRIMARY' : 'PRIMARIO', 102, y);
    doc.text('CLASS', 124, y);
    doc.text('SKU', 148, y, {align: 'right'});
    doc.text(pdfLang === 'en' ? 'PCS' : 'PZ', 162, y, {align: 'right'});
    doc.text('BUDGET EUR', 182, y, {align: 'right'});
    doc.text(hasSellOut ? 'ST%' : '% TEX', 196, y, {align: 'right'});
    y += 4.6;

    doc.setFont(sans, 'normal');
    doc.setFontSize(6.9);
    for (const c of filteredCodes) {
      y = ensureSpace(y, 4.8);
      const swatchRgb = hexToRgb(c.swatchHex);
      doc.setFillColor(...swatchRgb);
      doc.setDrawColor(168, 159, 145);
      doc.rect(14, y - 2.6, 2.6, 2.6, 'FD');

      doc.setTextColor(...ESPRESSO_RGB);
      doc.text(txt(c.colorName).slice(0, 24), 18, y);
      doc.text(txt(c.macroBlockTitle).slice(0, 20), 64, y);
      doc.text(txt(c.normalizedPrimary).slice(0, 12), 102, y);
      doc.text(txt(c.classification.toUpperCase()).slice(0, 10), 124, y);
      doc.text(String(c.skuCount), 148, y, {align: 'right'});
      doc.text(String(c.units), 162, y, {align: 'right'});
      doc.text(Math.round(c.value).toLocaleString('it-IT'), 182, y, {align: 'right'});
      doc.text(
        hasSellOut && c.sellThroughPct !== undefined
          ? `${c.sellThroughPct.toFixed(0)}%`
          : c.classification === 'metal'
            ? '-'
            : `${c.budgetSharePct.toFixed(1)}%`,
        196,
        y,
        {align: 'right'},
      );
      y += 4.4;
    }

    if (filteredCodes.length > 0) {
      const totSkus = filteredCodes.reduce((s, c) => s + c.skuCount, 0);
      const totUnits = filteredCodes.reduce((s, c) => s + c.units, 0);
      const totValue = filteredCodes.reduce((s, c) => s + c.value, 0);
      const totShare = filteredCodes.reduce(
        (s, c) => s + (c.classification === 'metal' ? 0 : c.budgetSharePct),
        0,
      );
      y = ensureSpace(y, 5.8);
      doc.setDrawColor(...CAMEL_RGB);
      doc.setLineWidth(0.35);
      doc.line(14, y - 3.3, 196, y - 3.3);
      doc.setFillColor(237, 227, 210);
      doc.rect(14, y - 3.1, 182, 5, 'F');
      doc.setFont(sans, 'bold');
      doc.setFontSize(7.2);
      doc.setTextColor(...NAVY_RGB);
      doc.text(
        pdfLang === 'en'
          ? `TOTAL (${filteredCodes.length} colors)`
          : `TOTALE (${filteredCodes.length} colori)`,
        15.5,
        y,
      );
      doc.text(String(totSkus), 148, y, {align: 'right'});
      doc.text(totUnits.toLocaleString('it-IT'), 162, y, {align: 'right'});
      doc.text(Math.round(totValue).toLocaleString('it-IT'), 182, y, {align: 'right'});
      doc.text(hasSellOut ? '-' : `${totShare.toFixed(1)}%`, 195, y, {align: 'right'});
      y += 5.4;
    }
  } else {
    const filteredBlocks = colorAnalysis.macroBlocks.filter((b) => {
      if (b.units === 0 && b.value === 0) return false;
      if (
        colorClassFilter === 'carryover' &&
        b.carryOverBudget <= 0 &&
        b.defaultClass !== 'carryover'
      ) {
        return false;
      }
      if (
        colorClassFilter === 'fashion' &&
        b.fashionBudget <= 0 &&
        b.defaultClass !== 'fashion'
      ) {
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

    // 5a. Macro-Blocks Summary Table
    y = ensureSpace(y, 24);
    doc.setFont(serif, 'bold');
    doc.setFontSize(11.5);
    doc.setTextColor(...NAVY_RGB);
    doc.text(
      txt(
        pdfLang === 'en'
          ? `Macro-Blocks Color Matrix (${filteredBlocks.length})`
          : `Matrice Macro-Blocchi Cromatici (${filteredBlocks.length})`,
      ),
      14,
      y,
    );
    doc.setDrawColor(...CAMEL_RGB);
    doc.line(14, y + 1.5, 196, y + 1.5);
    y += 5.8;

    const showBlockSellOut = colorAnalysis.hasSellOutData;
    doc.setFont(sans, 'bold');
    doc.setFontSize(6.8);
    doc.setTextColor(...CAMEL_RGB);
    doc.text('MACRO-BLOCCO', 14, y);
    doc.text('CLASSE', 78, y);
    doc.text('VAR.', 102, y, {align: 'right'});
    doc.text('SKU', 115, y, {align: 'right'});
    doc.text(pdfLang === 'en' ? 'PCS' : 'PEZZI', 130, y, {align: 'right'});
    doc.text('BUDGET EUR', 153, y, {align: 'right'});
    doc.text('% TEX.', 170, y, {align: 'right'});
    if (showBlockSellOut) {
      doc.text('SO PP %', 196, y, {align: 'right'});
    }
    y += 4.8;

    doc.setFont(sans, 'normal');
    doc.setFontSize(7.1);
    for (const b of filteredBlocks) {
      y = ensureSpace(y, 5);
      doc.setFillColor(...hexToRgb(b.swatchHex));
      doc.setDrawColor(168, 159, 145);
      doc.rect(14, y - 2.7, 2.8, 2.8, 'FD');

      doc.setTextColor(...NAVY_RGB);
      doc.setFont(sans, 'bold');
      doc.text(txt(b.title).slice(0, 32), 18.5, y);
      doc.setFont(sans, 'normal');
      doc.setTextColor(...ESPRESSO_RGB);
      const clsTxt =
        b.classificationState === 'carryover'
          ? 'STANDARD'
          : b.classificationState === 'fashion'
            ? 'FASHION'
            : b.classificationState === 'mixed'
              ? pdfLang === 'en'
                ? 'MIXED'
                : 'MISTO'
              : b.classificationState === 'metal'
                ? pdfLang === 'en'
                  ? 'METALS'
                  : 'METALLI'
                : 'DA CLASS.';
      doc.text(clsTxt, 78, y);
      doc.text(String(b.colorCount), 102, y, {align: 'right'});
      doc.text(String(b.skuCount), 115, y, {align: 'right'});
      doc.text(b.units.toLocaleString('it-IT'), 130, y, {align: 'right'});
      doc.text(Math.round(b.value).toLocaleString('it-IT'), 153, y, {align: 'right'});
      doc.text(
        b.isMetalBlock ? (pdfLang === 'en' ? 'Excl.' : 'Escl.') : `${b.budgetSharePct.toFixed(1)}%`,
        170,
        y,
        {align: 'right'},
      );
      if (showBlockSellOut) {
        doc.setTextColor(...SAGE_RGB);
        doc.text(
          b.sellOutFullPricePct !== null
            ? `${b.sellOutFullPricePct.toFixed(1)}% (${b.sellOutSoldFullPrice}/${b.sellOutPurchased})`
            : '-',
          196,
          y,
          {align: 'right'},
        );
      }
      y += 4.7;
    }

    if (filteredBlocks.length > 0) {
      const sumVars = filteredBlocks.reduce((s, b) => s + b.colorCount, 0);
      const sumSkus = filteredBlocks.reduce((s, b) => s + b.skuCount, 0);
      const sumUnits = filteredBlocks.reduce((s, b) => s + b.units, 0);
      const sumValue = filteredBlocks.reduce((s, b) => s + b.value, 0);
      const sumTextilePct = filteredBlocks.reduce(
        (s, b) => s + (b.isMetalBlock ? 0 : b.budgetSharePct),
        0,
      );
      y = ensureSpace(y, 5.8);
      doc.setDrawColor(...CAMEL_RGB);
      doc.setLineWidth(0.35);
      doc.line(14, y - 3.3, 196, y - 3.3);
      doc.setFillColor(237, 227, 210);
      doc.rect(14, y - 3.1, 182, 5, 'F');
      doc.setFont(sans, 'bold');
      doc.setFontSize(7.2);
      doc.setTextColor(...NAVY_RGB);
      doc.text(
        pdfLang === 'en'
          ? `TOTAL (${filteredBlocks.length} blocks)`
          : `TOTALE (${filteredBlocks.length} blocchi)`,
        15.5,
        y,
      );
      doc.text(String(sumVars), 102, y, {align: 'right'});
      doc.text(String(sumSkus), 115, y, {align: 'right'});
      doc.text(sumUnits.toLocaleString('it-IT'), 130, y, {align: 'right'});
      doc.text(Math.round(sumValue).toLocaleString('it-IT'), 153, y, {align: 'right'});
      doc.text(`${sumTextilePct.toFixed(1)}%`, 170, y, {align: 'right'});
      if (showBlockSellOut) {
        doc.setTextColor(...SAGE_RGB);
        doc.text(
          colorAnalysis.totalSellOutFullPricePct !== null
            ? `${colorAnalysis.totalSellOutFullPricePct.toFixed(1)}% (${colorAnalysis.totalSellOutSoldFullPrice}/${colorAnalysis.totalSellOutPurchased})`
            : '-',
          195,
          y,
          {align: 'right'},
        );
      }
      y += 5.4;
    }

    // 5b. Unabridged Per-Block Detailed Color Codes (so zero accordion details are omitted!)
    const blocksWithEntries = filteredBlocks.filter((b) => b.entries.length > 0);
    if (blocksWithEntries.length > 0) {
      y += 4;
      y = ensureSpace(y, 22);
      doc.setFont(serif, 'bold');
      doc.setFontSize(11.5);
      doc.setTextColor(...NAVY_RGB);
      doc.text(
        txt(
          pdfLang === 'en'
            ? 'Full Color Breakdown by Macro-Block'
            : 'Dettaglio Integrale Codici Colore per Macro-Blocco',
        ),
        14,
        y,
      );
      doc.setDrawColor(...CAMEL_RGB);
      doc.line(14, y + 1.5, 196, y + 1.5);
      y += 5.5;

      for (const b of blocksWithEntries) {
        const blockEntries = b.entries.filter((c) => {
          if (colorClassFilter !== 'all' && c.classification !== colorClassFilter) {
            return false;
          }
          if (!q) return true;
          return (
            c.colorName.toLowerCase().includes(q) ||
            c.colorCode.toLowerCase().includes(q) ||
            c.normalizedPrimary.toLowerCase().includes(q) ||
            b.title.toLowerCase().includes(q)
          );
        });
        if (blockEntries.length === 0) continue;

        y = ensureSpace(y, 16);
        doc.setFillColor(248, 244, 236);
        doc.setDrawColor(...CAMEL_RGB);
        doc.setLineWidth(0.25);
        doc.rect(14, y, 182, 6, 'FD');
        doc.setFillColor(...hexToRgb(b.swatchHex));
        doc.rect(16, y + 1.5, 3, 3, 'F');
        doc.setFont(sans, 'bold');
        doc.setFontSize(7.5);
        doc.setTextColor(...NAVY_RGB);
        doc.text(txt(`${b.title} (${blockEntries.length})`), 21, y + 4.1);
        doc.setTextColor(...GOLD_RGB);
        doc.text(
          txt(`EUR ${Math.round(b.value).toLocaleString('it-IT')} · ${b.units} pz`),
          194,
          y + 4.1,
          {align: 'right'},
        );
        y += 8.2;

        const hasSellOut = blockEntries.some((c) => c.sellThroughPct !== undefined);
        doc.setFont(sans, 'bold');
        doc.setFontSize(6.5);
        doc.setTextColor(...MUTED_RGB);
        doc.text('CODICE COLORE', 16, y);
        doc.text(pdfLang === 'en' ? 'PRIMARY' : 'PRIMARIO', 78, y);
        doc.text('CLASSE', 110, y);
        doc.text('SKU', 138, y, {align: 'right'});
        doc.text('PZ', 152, y, {align: 'right'});
        doc.text('EUR', 174, y, {align: 'right'});
        doc.text(hasSellOut ? 'ST%' : '% TEX', 194, y, {align: 'right'});
        y += 3.8;

        doc.setFont(sans, 'normal');
        doc.setFontSize(6.8);
        for (const row of blockEntries) {
          y = ensureSpace(y, 4.4);
          doc.setFillColor(...hexToRgb(row.swatchHex));
          doc.setDrawColor(168, 159, 145);
          doc.rect(16, y - 2.4, 2.3, 2.3, 'FD');
          doc.setTextColor(...ESPRESSO_RGB);
          doc.text(txt(row.colorName).slice(0, 30), 20, y);
          doc.text(txt(row.normalizedPrimary).slice(0, 16), 78, y);
          const rowCls =
            row.classification === 'carryover'
              ? 'STANDARD'
              : row.classification === 'fashion'
                ? 'FASHION'
                : row.classification === 'metal'
                  ? 'METALLI'
                  : 'DA CLASS.';
          doc.text(rowCls, 110, y);
          doc.text(String(row.skuCount), 138, y, {align: 'right'});
          doc.text(String(row.units), 152, y, {align: 'right'});
          doc.text(Math.round(row.value).toLocaleString('it-IT'), 174, y, {align: 'right'});
          doc.text(
            hasSellOut && row.sellThroughPct !== undefined
              ? `${row.sellThroughPct.toFixed(0)}%`
              : row.classification === 'metal'
                ? '-'
                : `${row.budgetSharePct.toFixed(1)}%`,
            194,
            y,
            {align: 'right'},
          );
          y += 4.1;
        }
        const blkSkus = blockEntries.reduce((s, r) => s + r.skuCount, 0);
        const blkUnits = blockEntries.reduce((s, r) => s + r.units, 0);
        const blkValue = blockEntries.reduce((s, r) => s + r.value, 0);
        const blkShare = blockEntries.reduce(
          (s, r) => s + (r.classification === 'metal' ? 0 : r.budgetSharePct),
          0,
        );
        y = ensureSpace(y, 5.2);
        doc.setFillColor(237, 227, 210);
        doc.rect(14, y - 3, 182, 4.6, 'F');
        doc.setFont(sans, 'bold');
        doc.setFontSize(6.9);
        doc.setTextColor(...NAVY_RGB);
        doc.text(
          pdfLang === 'en'
            ? `BLOCK TOTAL (${blockEntries.length})`
            : `TOTALE BLOCCO (${blockEntries.length})`,
          16,
          y,
        );
        doc.text(String(blkSkus), 138, y, {align: 'right'});
        doc.text(blkUnits.toLocaleString('it-IT'), 152, y, {align: 'right'});
        doc.text(Math.round(blkValue).toLocaleString('it-IT'), 174, y, {align: 'right'});
        doc.text(
          hasSellOut ? '-' : b.isMetalBlock ? (pdfLang === 'en' ? 'Excl.' : 'Escl.') : `${blkShare.toFixed(1)}%`,
          194,
          y,
          {align: 'right'},
        );
        y += 5.2;
      }

      const allDisplayedEntries = blocksWithEntries.flatMap((b) =>
        b.entries.filter((c) => {
          if (colorClassFilter !== 'all' && c.classification !== colorClassFilter) {
            return false;
          }
          if (!q) return true;
          return (
            c.colorName.toLowerCase().includes(q) ||
            c.colorCode.toLowerCase().includes(q) ||
            c.normalizedPrimary.toLowerCase().includes(q) ||
            b.title.toLowerCase().includes(q)
          );
        }),
      );
      if (allDisplayedEntries.length > 0) {
        const gSkus = allDisplayedEntries.reduce((s, r) => s + r.skuCount, 0);
        const gUnits = allDisplayedEntries.reduce((s, r) => s + r.units, 0);
        const gValue = allDisplayedEntries.reduce((s, r) => s + r.value, 0);
        const gShare = allDisplayedEntries.reduce(
          (s, r) => s + (r.classification === 'metal' ? 0 : r.budgetSharePct),
          0,
        );
        y = ensureSpace(y, 7);
        doc.setDrawColor(...NAVY_RGB);
        doc.setLineWidth(0.35);
        doc.line(14, y - 3.4, 196, y - 3.4);
        doc.setFillColor(237, 227, 210);
        doc.rect(14, y - 3.2, 182, 5.4, 'F');
        doc.setFont(sans, 'bold');
        doc.setFontSize(7.4);
        doc.setTextColor(...NAVY_RGB);
        doc.text(
          pdfLang === 'en'
            ? `GRAND TOTAL COLOR CODES (${allDisplayedEntries.length})`
            : `TOTALE GENERALE CODICI COLORE (${allDisplayedEntries.length})`,
          16,
          y + 0.3,
        );
        doc.text(`${gSkus} SKU`, 138, y + 0.3, {align: 'right'});
        doc.text(`${gUnits.toLocaleString('it-IT')} pz`, 155, y + 0.3, {align: 'right'});
        doc.text(`EUR ${Math.round(gValue).toLocaleString('it-IT')}`, 182, y + 0.3, {
          align: 'right',
        });
        doc.text(`${gShare.toFixed(1)}%`, 194, y + 0.3, {align: 'right'});
        y += 6;
      }
    }
  }

  return y;
}



export interface ExportProductManagerPdfParams {
  marketLabel: string;
  retailerName?: string;
  orders?: OrderRow[];
  refRows?: RefRow[];
  sellOutRows?: SellOutRow[];
  colorOverrides?: Record<string, PmColorClass>;
  blueprint?: PmBlueprintReport;
  sizeAnalysis?: SizeCurveAnalysis;
  topBottomAnalysis?: TopBottomRatioAnalysis;
  colorAnalysis?: ColorMatrixAnalysis;
  depthAnalysis?: DepthAssortmentAnalysis;
  whatIf?: WhatIfSimulationResult;
  sellOutFileName?: string | null;
  lang?: PmLang;
  selectedSpecLabel?: string;
  idealConfig?: IdealCurveConfig;
  filteredTopBottomSkus?: TopBottomSkuItem[];
  tbMacroFilter?: string;
  tbSkuSearch?: string;
  colorViewMode?: 'blocks' | 'codes';
  colorClassFilter?: string;
  colorSearch?: string;
  clusterChartMetric?: 'value' | 'units';
  clusterChartColorMode?: 'cluster' | 'variant';
  selectedColorCluster?: string;
  reconciliation?: OrderReportReconciliation;
  orderStats?: OrderStats | null;
}

export async function generateProductManagerPdfDoc(
  params: ExportProductManagerPdfParams,
): Promise<{
  doc: jsPDF;
  filename: string;
  reconciliation?: OrderReportReconciliation;
  blueprint: PmBlueprintReport;
}> {
  const {
    marketLabel,
    retailerName,
    orders = [],
    refRows = [],
    sellOutRows = [],
    colorOverrides = {},
    sellOutFileName = null,
    lang = 'it',
    reconciliation,
    orderStats = null,
  } = params;

  const blueprint =
    params.blueprint ??
    computePmBlueprintReport({
      orders,
      refRows,
      sellOutRows,
      colorOverrides,
      orderStats,
      reconciliation,
      marketLabel,
      sellOutFileName,
      lang,
    });

  const doc = new jsPDF({unit: 'mm', format: 'a4', compress: true});
  const {fonts, addPage} = await renderBlueprintPdfDocument({
    doc,
    blueprint,
    marketLabel,
    retailerName,
    reconciliation,
  });

  const pdfSectionLang: 'it' | 'en' = lang === 'en' ? 'en' : 'it';
  const bpSectionHeading = `Garderobe · Product Manager · ${marketLabel}`;
  const ensureBlueprintSpace = (currY: number, needed: number): number => {
    if (currY + needed > 282) {
      return addPage();
    }
    return currY;
  };

  const collectionFallback =
    !params.topBottomAnalysis && orders.length > 0 && refRows.length > 0
      ? analyzeCollection(refRows, orders)
      : undefined;
  const effectiveColorAnalysis =
    params.colorAnalysis ??
    (orders.length > 0
      ? analyzeColorMatrix(
          orders,
          refRows,
          colorOverrides,
          sellOutRows,
          pdfSectionLang,
        )
      : undefined);
  const effectiveTopBottom =
    params.topBottomAnalysis ??
    (orders.length > 0
      ? analyzeTopBottomRatio(
          orders,
          refRows,
          pdfSectionLang,
          collectionFallback,
          sellOutRows,
        )
      : undefined);

  const effectiveSizeAnalysis =
    params.sizeAnalysis ??
    (orders.length > 0
      ? analyzeSizeCurve(
          orders,
          refRows,
          'all',
          params.idealConfig,
          sellOutRows,
          pdfSectionLang,
        )
      : undefined);

  const hasSizeSection = Boolean(
    effectiveSizeAnalysis && effectiveSizeAnalysis.points.length > 0,
  );
  const hasColorSection = Boolean(
    effectiveColorAnalysis &&
      (effectiveColorAnalysis.entries.length > 0 ||
        effectiveColorAnalysis.macroBlocks.length > 0),
  );

  const rawSeasonCode = blueprint.meta.season?.split(/\s+/)[0] || 'FW27';
  let nextSecNum = 7;

  // Section 7: Size Curve Distribution vs Benchmark
  if (hasSizeSection && effectiveSizeAnalysis) {
    const sizeStartY = addPage();
    const curSec = nextSecNum++;
    renderPmActiveSizes({
      doc,
      y: sizeStartY,
      sectionHeading: bpSectionHeading,
      marketLabel,
      pdfLang: pdfSectionLang,
      sizeAnalysis: effectiveSizeAnalysis,
      selectedSpecLabel: params.selectedSpecLabel,
      idealConfig: params.idealConfig,
      reconciliation,
      checkSpace: ensureBlueprintSpace,
      fonts,
      seasonLabel: rawSeasonCode,
      sectionTitle:
        lang === 'en'
          ? `${curSec}. Order ${rawSeasonCode} Distribution vs. Benchmark Curve`
          : lang === 'ru'
            ? `${curSec}. Распределение заказа ${rawSeasonCode} и эталонная кривая`
            : `${curSec}. Distribuzione Ordine ${rawSeasonCode} vs. Curva Benchmark`,
    });
  }

  // Section 8: Ordered Colors Visual Analysis & Color Matrix (with histograms)
  if (hasColorSection && effectiveColorAnalysis) {
    const colorStartY = addPage();
    const curSec = nextSecNum++;
    renderPmActiveColors({
      doc,
      y: colorStartY,
      sectionHeading: bpSectionHeading,
      marketLabel,
      pdfLang: pdfSectionLang,
      colorAnalysis: effectiveColorAnalysis,
      colorViewMode: params.colorViewMode ?? 'blocks',
      colorClassFilter: params.colorClassFilter ?? 'all',
      colorSearch: params.colorSearch ?? '',
      clusterChartMetric: params.clusterChartMetric ?? 'value',
      clusterChartColorMode: params.clusterChartColorMode ?? 'cluster',
      selectedColorCluster: params.selectedColorCluster ?? 'all',
      checkSpace: ensureBlueprintSpace,
      fonts,
      sectionTitle:
        lang === 'en'
          ? `${curSec}. Ordered Colors Visual Analysis & Color Matrix`
          : lang === 'ru'
            ? `${curSec}. Визуальный анализ заказанных цветов и цветовая матрица`
            : `${curSec}. Analisi Visiva & Dettagliata dei Colori Ordinati`,
    });
  }

  // Section 9: Ordered Look Figurines & Proposals by Garderobe (most to least complete)
  if (
    effectiveTopBottom &&
    effectiveTopBottom.orderedGarderobeBlocks.length > 0
  ) {
    const gardStartY = addPage();
    const curSec = nextSecNum++;
    const gardCount = effectiveTopBottom.orderedGarderobeBlocks.length;
    await renderTopBottomGarderobeBlocks({
      doc,
      y: gardStartY,
      blocks: effectiveTopBottom.orderedGarderobeBlocks,
      priorityMacro: effectiveTopBottom.recommendedPriorityMacro,
      pdfLang: pdfSectionLang,
      checkSpace: ensureBlueprintSpace,
      fonts,
      sectionTitle:
        lang === 'en'
          ? `${curSec}. Ordered Looks & Garderobe Proposals (${gardCount} Garderobes · Most to Least Complete)`
          : lang === 'ru'
            ? `${curSec}. Заказанные образы и предложения по Garderobe (${gardCount} Garderobe · От самых полных)`
            : `${curSec}. Figurini Ordinati e Proposte per Garderobe (${gardCount} Garderobe · Dal più completo al meno completo)`,
    });
  }

  const pdfFilename = buildBlueprintPdfFilename(retailerName, marketLabel);
  return {doc, filename: pdfFilename, reconciliation, blueprint};
}

export async function exportProductManagerPdf(
  params: ExportProductManagerPdfParams,
) {
  const {doc, filename, reconciliation, blueprint} =
    await generateProductManagerPdfDoc(params);
  forceDownloadPdf(doc, filename);
  return {filename, reconciliation, blueprint};
}

export async function exportRevisedOrderExcel(
  params: Pick<
    ExportProductManagerPdfParams,
    | 'marketLabel'
    | 'retailerName'
    | 'orders'
    | 'refRows'
    | 'sellOutRows'
    | 'colorOverrides'
    | 'blueprint'
    | 'sellOutFileName'
    | 'lang'
    | 'reconciliation'
    | 'orderStats'
  >,
): Promise<{filename: string; workbook: ExcelJS.Workbook; blueprint: PmBlueprintReport}> {
  const {
    marketLabel,
    retailerName,
    orders = [],
    refRows = [],
    sellOutRows = [],
    colorOverrides = {},
    sellOutFileName = null,
    lang = 'it',
    reconciliation,
    orderStats = null,
  } = params;

  const blueprint =
    params.blueprint ??
    computePmBlueprintReport({
      orders,
      refRows,
      sellOutRows,
      colorOverrides,
      orderStats,
      reconciliation,
      marketLabel,
      sellOutFileName,
      lang,
    });

  const workbook = await buildRevisedOrderWorkbook(blueprint);
  const filename = buildRevisedOrderExcelFilename(retailerName);
  await downloadWorkbook(workbook, filename);
  return {filename, workbook, blueprint};
}

export async function exportProductManagerActiveTabPdf(
  params: ExportPmActiveTabParams,
) {
  const {
    activeTab,
    marketLabel,
    lang = 'it',
    sellOutFileName,
    sizeAnalysis,
    selectedSpecLabel,
    idealConfig,
    topBottomAnalysis,
    filteredTopBottomSkus,
    tbMacroFilter = 'all',
    tbSkuSearch = '',
    colorAnalysis,
    colorViewMode = 'blocks',
    colorClassFilter = 'all',
    colorSearch = '',
    clusterChartMetric = 'value',
    clusterChartColorMode = 'cluster',
    selectedColorCluster = 'all',
    depthAnalysis,
    filteredDepthSkus,
    whatIf,
    cutPercent,
    skuRiskFilter = 'all',
    skuSearch = '',
    auditAnalysis,
    filteredAuditRows,
    auditFilterSummary,
    benchmarkFileName,
  } = params;

  const pdfLang: 'it' | 'en' = lang === 'en' || lang === 'ru' ? 'en' : 'it';
  const doc = new jsPDF({unit: 'mm', format: 'a4', compress: true});

  const sectionHeading = PM_TAB_TITLES[activeTab][pdfLang];
  drawPmActiveTabHeader(doc, sectionHeading, marketLabel, pdfLang);
  let y = 37;

  if (activeTab === 'topBottom') {
    y = await renderPmActiveTopBottom({
      doc,
      y,
      sectionHeading,
      marketLabel,
      pdfLang,
      topBottomAnalysis,
      filteredTopBottomSkus,
      tbMacroFilter,
      tbSkuSearch,
    });
  } else if (activeTab === 'sizes') {
    y = renderPmActiveSizes({
      doc,
      y,
      sectionHeading,
      marketLabel,
      pdfLang,
      sizeAnalysis,
      selectedSpecLabel,
      idealConfig,
    });
  } else if (activeTab === 'colors') {
    y = renderPmActiveColors({
      doc,
      y,
      sectionHeading,
      marketLabel,
      pdfLang,
      colorAnalysis,
      colorViewMode,
      colorClassFilter,
      colorSearch,
      clusterChartMetric,
      clusterChartColorMode,
      selectedColorCluster,
    });
  } else if (activeTab === 'depth') {
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8.5);
    doc.setTextColor(...ESPRESSO_RGB);
    doc.text(
      pdfSafe(
        `Avg depth: ${depthAnalysis.avgDepthGlobal.toFixed(1)} pcs/size  |  High-Risk SKUs: ${depthAnalysis.highRiskCount} / ${depthAnalysis.totalSkus}  |  What-If (${cutPercent}% tail trim): EUR ${Math.round(whatIf.freedBudget).toLocaleString('it-IT')} released`,
      ),
      14,
      y,
    );
    y += 7;

    const skusToPrint = filteredDepthSkus ?? depthAnalysis.skus;
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7.4);
    doc.setTextColor(...CAMEL_RGB);
    doc.text(
      pdfSafe(
        `SKU LIST (${skusToPrint.length} · filter: ${skuRiskFilter}${skuSearch ? ` "${skuSearch}"` : ''})`,
      ),
      14,
      y,
    );
    y += 5;

    doc.text('STYLE / COLOR', 14, y);
    doc.text('VAR.', 90, y, {align: 'right'});
    doc.text('46 / 48', 108, y, {align: 'right'});
    doc.text('DEPTH', 126, y, {align: 'right'});
    doc.text('RECOMMENDED ACTION', 132, y);
    y += 4.8;

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.2);
    doc.setTextColor(...ESPRESSO_RGB);
    for (const sku of skusToPrint) {
      y = ensurePmActiveSpace(doc, y, 4.8, sectionHeading, marketLabel, pdfLang);
      doc.text(pdfSafe(`${sku.styleName} · ${sku.colorName}`).slice(0, 36), 14, y);
      doc.text(String(sku.optionVariants), 90, y, {align: 'right'});
      doc.text(`${sku.size46Qty.toFixed(0)} / ${sku.size48Qty.toFixed(0)}`, 108, y, {
        align: 'right',
      });
      doc.text(sku.avgDepthPerSize.toFixed(1), 126, y, {align: 'right'});
      doc.text(pdfSafe(sku.recommendation).slice(0, 36), 132, y);
      y += 4.4;
    }
    if (skusToPrint.length > 0) {
      const sumVariants = skusToPrint.reduce((s, sku) => s + sku.optionVariants, 0);
      const sum46 = skusToPrint.reduce((s, sku) => s + sku.size46Qty, 0);
      const sum48 = skusToPrint.reduce((s, sku) => s + sku.size48Qty, 0);
      const sumUnits = skusToPrint.reduce((s, sku) => s + sku.units, 0);
      const sumValue = skusToPrint.reduce((s, sku) => s + sku.value, 0);
      const avgDepth =
        skusToPrint.reduce((s, sku) => s + sku.avgDepthPerSize, 0) / skusToPrint.length;
      y = ensurePmActiveSpace(doc, y, 5.8, sectionHeading, marketLabel, pdfLang);
      doc.setDrawColor(...CAMEL_RGB);
      doc.setLineWidth(0.35);
      doc.line(14, y - 3.3, 196, y - 3.3);
      doc.setFillColor(237, 227, 210);
      doc.rect(14, y - 3.1, 182, 5, 'F');
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(7.3);
      doc.setTextColor(...NAVY_RGB);
      doc.text(
        pdfLang === 'en'
          ? `TOTAL (${skusToPrint.length} SKUs)`
          : `TOTALE (${skusToPrint.length} SKU)`,
        15.5,
        y,
      );
      doc.text(String(sumVariants), 90, y, {align: 'right'});
      doc.text(`${Math.round(sum46)} / ${Math.round(sum48)}`, 108, y, {align: 'right'});
      doc.text(avgDepth.toFixed(1), 126, y, {align: 'right'});
      doc.text(
        pdfSafe(
          `${sumUnits.toLocaleString('it-IT')} ${pdfLang === 'en' ? 'pcs' : 'pz'} · EUR ${Math.round(sumValue).toLocaleString('it-IT')}`,
        ),
        132,
        y,
      );
      y += 5.4;
    }
  } else if (activeTab === 'audit' && auditAnalysis) {
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8.5);
    doc.setTextColor(...NAVY_RGB);
    doc.text(
      pdfSafe(
        `Benchmark: ${benchmarkFileName ?? auditAnalysis.mode}  |  Alignment: ${auditAnalysis.kpis.globalAlignmentScore.toFixed(1)}%  |  Over-Buying: ${auditAnalysis.kpis.overBuyingUnits} pcs  |  Under-Buying: ${auditAnalysis.kpis.underBuyingUnits} pcs  |  Conflicts: ${auditAnalysis.kpis.conflictCount}`,
      ),
      14,
      y,
    );
    y += 5;
    if (auditFilterSummary) {
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(7.6);
      doc.setTextColor(...MUTED_RGB);
      doc.text(pdfSafe(auditFilterSummary), 14, y);
      y += 5;
    }

    const auditRows = filteredAuditRows ?? auditAnalysis.rows;
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7);
    doc.setTextColor(...CAMEL_RGB);
    doc.text('STORE', 14, y);
    doc.text('CATEGORY', 54, y);
    doc.text('SIZE', 86, y);
    doc.text('ORD.', 102, y, {align: 'right'});
    doc.text('ORD %', 118, y, {align: 'right'});
    doc.text('REC %', 134, y, {align: 'right'});
    doc.text('DELTA', 150, y, {align: 'right'});
    doc.text('BUYER ACTION', 155, y);
    y += 4.5;

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7);
    doc.setTextColor(...ESPRESSO_RGB);
    for (const r of auditRows.slice(0, 160)) {
      y = ensurePmActiveSpace(doc, y, 4.6, sectionHeading, marketLabel, pdfLang);
      doc.text(pdfSafe(r.nomePuntoVendita).slice(0, 20), 14, y);
      doc.text(pdfSafe(r.categoriaMerceologica).slice(0, 16), 54, y);
      doc.text(pdfSafe(r.taglia), 86, y);
      doc.text(String(r.quantitaOrdineCaricato), 102, y, {align: 'right'});
      doc.text(`${r.quotaOrdinePct.toFixed(1)}%`, 118, y, {align: 'right'});
      doc.text(`${r.curvaConsigliataPct.toFixed(1)}%`, 134, y, {align: 'right'});
      doc.text(
        `${r.scostamentoConsigliataPp >= 0 ? '+' : ''}${r.scostamentoConsigliataPp.toFixed(1)}pp`,
        150,
        y,
        {align: 'right'},
      );
      doc.text(pdfSafe(r.suggestedAction).slice(0, 24), 155, y);
      y += 4.2;
    }
    if (auditRows.length > 0) {
      const sumOrd = auditRows.reduce((s, r) => s + r.quantitaOrdineCaricato, 0);
      const sumDelta = auditRows.reduce((s, r) => s + r.deltaPezzi, 0);
      const overCnt = auditRows.filter((r) => r.status === 'sovra_ordinato').length;
      const underCnt = auditRows.filter((r) => r.status === 'sotto_ordinato').length;
      const okCnt = auditRows.filter((r) => r.status === 'allineato').length;
      y = ensurePmActiveSpace(doc, y, 5.8, sectionHeading, marketLabel, pdfLang);
      doc.setDrawColor(...CAMEL_RGB);
      doc.setLineWidth(0.35);
      doc.line(14, y - 3.3, 196, y - 3.3);
      doc.setFillColor(237, 227, 210);
      doc.rect(14, y - 3.1, 182, 5, 'F');
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(7.1);
      doc.setTextColor(...NAVY_RGB);
      doc.text(
        pdfLang === 'en'
          ? `TOTAL (${auditRows.length} rows)`
          : `TOTALE (${auditRows.length} righe)`,
        15.5,
        y,
      );
      doc.text(sumOrd.toLocaleString('it-IT'), 102, y, {align: 'right'});
      doc.text(`${sumDelta >= 0 ? '+' : ''}${sumDelta} pz`, 150, y, {align: 'right'});
      doc.text(
        pdfSafe(`${overCnt} sovra / ${underCnt} sotto / ${okCnt} ok`),
        155,
        y,
      );
      y += 5.4;
    }
  }

  if (sellOutFileName) {
    y = ensurePmActiveSpace(doc, y, 10, sectionHeading, marketLabel, pdfLang);
    y += 3;
    doc.setFont('helvetica', 'italic');
    doc.setFontSize(7.2);
    doc.setTextColor(...MUTED_RGB);
    doc.text(pdfSafe(`Sell-Out Benchmark: ${sellOutFileName}`), 14, y);
  }

  forceDownloadPdf(
    doc,
    `garderobe-${PM_TAB_TITLES[activeTab].slug}-${sanitizeFilenameSlug(marketLabel)}.pdf`,
  );
}

