import ExcelJS from 'exceljs';
import {jsPDF} from 'jspdf';
import type {
  AuditAnalysisResult,
  AuditRowResult,
  CollectionAnalysis,
  LookAnalysis,
  OrderRow,
  RefRow,
  ReportTableRow,
} from '../types/garderobe';
import type {
  ColorMatrixAnalysis,
  DepthAssortmentAnalysis,
  SizeCurveAnalysis,
  TopBottomOrderedGarderobeBlock,
  TopBottomRatioAnalysis,
  TopBottomSkuItem,
  WhatIfSimulationResult,
} from './productManager';
import type {PmLang} from './pmI18n';
import {compareLooksForDisplay} from './analysis';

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
const PDF_IMAGE_MAX_DIM = 240;
const PDF_JPEG_QUALITY = 0.65;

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

export function getDisplayImageUrl(src: string): string {
  if (!src) return '';
  if (
    src.startsWith('/src/assets/') ||
    src.startsWith('data:') ||
    src.startsWith('blob:')
  ) {
    return src;
  }
  return `/api/public/img?url=${encodeURIComponent(src)}`;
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

async function normalizeBlobForPdf(
  blob: Blob,
  alias: string,
): Promise<CachedImage | null> {
  if (typeof document === 'undefined') return null;

  if (typeof createImageBitmap !== 'undefined') {
    let bitmap: ImageBitmap | null = null;
    try {
      bitmap = await createImageBitmap(blob, {imageOrientation: 'from-image'});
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
  timeoutMs = 8000,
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
    const dataUrl = await new Promise<string | null>((resolve) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result));
      reader.onerror = () => resolve(null);
      reader.readAsDataURL(blob);
    });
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
  if (src.startsWith('/')) {
    const directLocal = await fetchBlobAsCachedImage(src, alias);
    if (directLocal.asset) return directLocal.asset;
  }
  const proxied = getDisplayImageUrl(src);
  const fromProxy = await fetchBlobAsCachedImage(proxied, alias, 4500);
  if (fromProxy.asset) return fromProxy.asset;
  // Only fall back to direct fetch if the proxy route itself is missing (404/network failure),
  // avoiding redundant CORS errors or double timeouts when upstream already failed.
  if (
    proxied !== src &&
    (fromProxy.httpStatus === null || fromProxy.httpStatus === 404)
  ) {
    const fromDirect = await fetchBlobAsCachedImage(src, alias, 2500);
    if (fromDirect.asset) return fromDirect.asset;
  }
  return PLACEHOLDER_IMAGE;
}

async function preloadImageAssets(urls: string[], concurrency = 10): Promise<void> {
  if (urls.length === 0) return;
  let cursor = 0;
  const workerCount = Math.min(concurrency, urls.length);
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
    if (asset.placeholder) {
      setTimeout(() => {
        if (imageCache.get(src) === promise) {
          imageCache.delete(src);
        }
      }, 30_000);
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

  forceDownloadPdf(doc, `garderobe-${sanitizeFilenameSlug(meta.title)}.pdf`);
}

export async function exportSummaryPdf(
  analysis: CollectionAnalysis,
  meta: {title: string; subtitle: string},
) {
  await exportTablePdf(
    meta,
    ['Garderobe', 'Looks', 'Complete', 'Compl. %', 'Pcs', 'Value EUR'],
    analysis.garderobes.map((gr) => ({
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
  );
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

async function embedWorkbookImage(
  wb: ExcelJS.Workbook,
  ws: ExcelJS.Worksheet,
  rowIndex: number,
  src: string,
) {
  if (!src) return;
  try {
    const img = await loadImageAsset(src);
    if (img.placeholder) return;
    const imageId = wb.addImage({
      buffer: img.buffer,
      extension: img.extension,
    });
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
) {
  const wb = new ExcelJS.Workbook();
  const getLookPhoto = (look: LookAnalysis) =>
    look.fotolook ||
    look.lookPhoto ||
    look.items.find((i) => i.ref.photo)?.ref.photo ||
    '';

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
  orderSheet.getColumn(11).numFmt = '#,##0.00 "€"';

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
}

const NAVY_RGB: [number, number, number] = [27, 42, 74];
const CAMEL_RGB: [number, number, number] = [182, 141, 76];

function drawPmHeader(doc: jsPDF, marketLabel: string, pdfLang: 'it' | 'en') {
  doc.setFillColor(...NAVY_RGB);
  doc.rect(0, 0, 210, 28, 'F');
  doc.setTextColor(251, 249, 245);
  doc.setFont('times', 'normal');
  doc.setFontSize(20);
  doc.text(
    pdfLang === 'en'
      ? 'Product Manager · FW27 Strategic Diagnosis'
      : 'Product Manager · Diagnosi Strategica FW27',
    14,
    14,
  );
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8.5);
  doc.setTextColor(...CAMEL_RGB);
  doc.text(
    pdfLang === 'en'
      ? `LUXURY FASHION / EXTRA-FINE KNITWEAR  ·  SCOPE: ${marketLabel.toUpperCase()}`
      : `MODA LUSSO / MAGLIERIA EXTRA FINE  ·  PERIMETRO: ${marketLabel.toUpperCase()}`,
    14,
    22,
  );
  doc.setTextColor(215, 208, 196);
  doc.text(
    new Date().toLocaleDateString(pdfLang === 'en' ? 'en-GB' : 'it-IT'),
    196,
    22,
    {align: 'right'},
  );
  doc.setTextColor(...ESPRESSO_RGB);
}

function ensurePmSpace(
  doc: jsPDF,
  y: number,
  needed: number,
  marketLabel: string,
  pdfLang: 'it' | 'en',
): number {
  if (y + needed > 282) {
    doc.addPage();
    drawPmHeader(doc, marketLabel, pdfLang);
    return 38;
  }
  return y;
}

export async function exportProductManagerPdf(params: {
  marketLabel: string;
  sizeAnalysis: SizeCurveAnalysis;
  topBottomAnalysis?: TopBottomRatioAnalysis;
  colorAnalysis: ColorMatrixAnalysis;
  depthAnalysis: DepthAssortmentAnalysis;
  whatIf: WhatIfSimulationResult;
  sellOutFileName?: string | null;
  lang?: PmLang;
}) {
  const {
    marketLabel,
    sizeAnalysis,
    topBottomAnalysis,
    colorAnalysis,
    depthAnalysis,
    whatIf,
    sellOutFileName,
    lang = 'it',
  } = params;
  // jsPDF built-in Helvetica/Times fonts only encode Latin WinAnsi; use English for Russian mode
  const pdfLang: 'it' | 'en' = lang === 'en' || lang === 'ru' ? 'en' : 'it';

  const doc = new jsPDF({unit: 'mm', format: 'a4', compress: true});
  drawPmHeader(doc, marketLabel, pdfLang);
  let y = 38;

  // Executive KPI Summary
  doc.setFont('times', 'bold');
  doc.setFontSize(13);
  doc.setTextColor(...NAVY_RGB);
  doc.text(
    pdfLang === 'en'
      ? 'Executive Collection Summary'
      : 'Sintesi Esecutiva Collezione',
    14,
    y,
  );
  y += 6;

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(9);
  doc.setTextColor(...ESPRESSO_RGB);
  const kpiLines =
    pdfLang === 'en'
      ? [
          `FW27 Budget in scope: EUR ${Math.round(colorAnalysis.totalBudget).toLocaleString('en-US')}  (${colorAnalysis.totalUnits.toLocaleString('en-US')} pcs across ${depthAnalysis.totalSkus} SKUs)`,
          `Core size 46 (M): ${sizeAnalysis.coreSizeActualPct.toFixed(1)}% actual vs ${sizeAnalysis.coreSizeBenchmarkPct.toFixed(1)}% benchmark (band 44-48: ${sizeAnalysis.centralBandActualPct.toFixed(1)}%)`,
          `Color Balance: Standard ${colorAnalysis.carryOverPct.toFixed(1)}% / Fashion ${colorAnalysis.fashionPct.toFixed(1)}%  -  ${colorAnalysis.trafficLight.label}`,
          `Average depth: ${depthAnalysis.avgDepthGlobal.toFixed(1)} pcs/size  |  High-Risk Broken-Size SKUs: ${depthAnalysis.highRiskCount} (${depthAnalysis.highRiskValueSharePct.toFixed(1)}% budget)`,
        ]
      : [
          `Budget FW27 in analisi: EUR ${Math.round(colorAnalysis.totalBudget).toLocaleString('it-IT')}  (${colorAnalysis.totalUnits.toLocaleString('it-IT')} pz su ${depthAnalysis.totalSkus} SKU)`,
          `Taglia baricentro 46 (M): ${sizeAnalysis.coreSizeActualPct.toFixed(1)}% attuale vs ${sizeAnalysis.coreSizeBenchmarkPct.toFixed(1)}% benchmark (fascia 44-48: ${sizeAnalysis.centralBandActualPct.toFixed(1)}%)`,
          `Equilibrio Colore: Standard ${colorAnalysis.carryOverPct.toFixed(1)}% / Fashion ${colorAnalysis.fashionPct.toFixed(1)}%  —  ${colorAnalysis.trafficLight.label}`,
          `Profondita media: ${depthAnalysis.avgDepthGlobal.toFixed(1)} pz/taglia  |  SKU a Rischio Broken Sizes: ${depthAnalysis.highRiskCount} (${depthAnalysis.highRiskValueSharePct.toFixed(1)}% budget)`,
        ];
  if (sellOutFileName) {
    kpiLines.push(
      pdfLang === 'en'
        ? `Live Sell-Out benchmark active from file: ${sellOutFileName}`
        : `Benchmark Sell-Out attivo da file storico: ${sellOutFileName}`,
    );
  }
  for (const line of kpiLines) {
    const wrapped = doc.splitTextToSize(`•  ${line}`, 182) as string[];
    y = ensurePmSpace(doc, y, wrapped.length * 4.6 + 2, marketLabel, pdfLang);
    doc.text(wrapped, 14, y);
    y += wrapped.length * 4.6 + 1;
  }
  y += 4;

  // Section A — Size Curve
  y = ensurePmSpace(doc, y, 56, marketLabel, pdfLang);
  doc.setFont('times', 'bold');
  doc.setFontSize(12);
  doc.setTextColor(...NAVY_RGB);
  doc.text(pdfLang === 'en' ? 'A. Size Curve' : 'A. Curva Taglie', 14, y);
  doc.setDrawColor(...CAMEL_RGB);
  doc.line(14, y + 1.5, 196, y + 1.5);
  y += 7;

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(8);
  doc.setTextColor(...CAMEL_RGB);
  const sCols = [14, 34, 58, 86, 118, 152];
  doc.text(pdfLang === 'en' ? 'SIZE' : 'TAGLIA', sCols[0], y);
  doc.text(pdfLang === 'en' ? 'UNITS' : 'PEZZI', sCols[1], y);
  doc.text(pdfLang === 'en' ? 'ORDER %' : 'ORDINE %', sCols[2], y);
  doc.text(pdfLang === 'en' ? 'IDEAL %' : 'IDEALE %', sCols[3], y);
  doc.text(sizeAnalysis.hasSellOutBenchmark ? 'SELL-OUT %' : 'BENCHMARK %', sCols[4], y);
  doc.text('DELTA (pp)', sCols[5], y);
  y += 5;

  doc.setFont('helvetica', 'normal');
  doc.setTextColor(...ESPRESSO_RGB);
  for (const pt of sizeAnalysis.points) {
    doc.text(pt.sizeLabel, sCols[0], y);
    doc.text(pt.actualUnits.toLocaleString('it-IT'), sCols[1], y);
    doc.text(`${pt.actualPct.toFixed(1)}%`, sCols[2], y);
    doc.text(`${pt.idealPct.toFixed(1)}%`, sCols[3], y);
    doc.text(
      pt.sellOutPct !== null
        ? `${pt.sellOutPct.toFixed(1)}%`
        : `${pt.activeBenchmarkPct.toFixed(1)}%`,
      sCols[4],
      y,
    );
    doc.text(`${pt.deltaPct > 0 ? '+' : ''}${pt.deltaPct.toFixed(1)}`, sCols[5], y);
    y += 4.6;
  }

  y += 2;
  for (const alert of sizeAnalysis.alerts) {
    y = ensurePmSpace(doc, y, 11, marketLabel, pdfLang);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8);
    doc.setTextColor(
      alert.severity === 'critical' ? 185 : alert.severity === 'warning' ? 180 : 21,
      alert.severity === 'critical' ? 28 : alert.severity === 'warning' ? 83 : 128,
      alert.severity === 'critical' ? 28 : alert.severity === 'warning' ? 9 : 61,
    );
    doc.text(alert.title, 14, y);
    y += 4;
    doc.setFont('helvetica', 'normal');
    doc.setTextColor(...MUTED_RGB);
    const wrapped = doc.splitTextToSize(alert.detail, 180) as string[];
    doc.text(wrapped, 14, y);
    y += wrapped.length * 4 + 1.5;
  }

  if (topBottomAnalysis) {
    y = ensurePmSpace(doc, y, 54, marketLabel, pdfLang);
    y += 3;
    doc.setFont('times', 'bold');
    doc.setFontSize(12);
    doc.setTextColor(...NAVY_RGB);
    doc.text(
      pdfLang === 'en'
        ? 'B. Top / Bottom Ratio (SKU vs. 1.57 Benchmark)'
        : 'B. Rapporto Top / Bottom (SKU vs. Target 1,57)',
      14,
      y,
    );
    doc.setDrawColor(...CAMEL_RGB);
    doc.line(14, y + 1.5, 196, y + 1.5);
    y += 7;

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8.5);
    doc.setTextColor(...ESPRESSO_RGB);
    const ratioStr =
      topBottomAnalysis.orderTopBottomSkuRatio !== null
        ? topBottomAnalysis.orderTopBottomSkuRatio.toFixed(2)
        : 'N/A';
    const tbSummary =
      pdfLang === 'en'
        ? `Ordered SKUs: ${topBottomAnalysis.orderTopSkus} TOP / ${topBottomAnalysis.orderBottomSkus} BOTTOM = ${ratioStr}  (Recommended Target: 1.57)`
        : `SKU Ordinati: ${topBottomAnalysis.orderTopSkus} TOP / ${topBottomAnalysis.orderBottomSkus} BOTTOM = ${ratioStr}  (Target Consigliato: 1,57)`;
    doc.text(tbSummary, 14, y);
    y += 4.5;

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8);
    doc.setTextColor(...MUTED_RGB);
    const actLines = doc.splitTextToSize(
      `${topBottomAnalysis.diagnosisTitle} — ${topBottomAnalysis.primaryActionText}`,
      182,
    ) as string[];
    doc.text(actLines, 14, y);
    y += actLines.length * 4 + 2;

    doc.setFont('helvetica', 'bold');
    doc.setTextColor(...CAMEL_RGB);
    doc.text('MACRO ANALISI', 14, y);
    doc.text(pdfLang === 'en' ? 'ORD. SKUs' : 'SKU ORD.', 68, y);
    doc.text('ORD. %', 94, y);
    doc.text(pdfLang === 'en' ? 'CAT. SKUs' : 'SKU COLL.', 116, y);
    doc.text('CAT. %', 142, y);
    doc.text(pdfLang === 'en' ? 'UNITS' : 'PEZZI', 164, y);
    doc.text('BUDGET EUR', 180, y);
    y += 5;

    doc.setFont('helvetica', 'normal');
    doc.setTextColor(...ESPRESSO_RGB);
    for (const m of topBottomAnalysis.macroBreakdown) {
      if (m.orderSkus === 0 && m.catalogSkus === 0) continue;
      y = ensurePmSpace(doc, y, 5.5, marketLabel, pdfLang);
      doc.text(m.label, 14, y);
      doc.text(String(m.orderSkus), 68, y);
      doc.text(`${m.orderSkuPct.toFixed(1)}%`, 94, y);
      doc.text(String(m.catalogSkus), 116, y);
      doc.text(`${m.catalogSharePct.toFixed(1)}%`, 142, y);
      doc.text(String(m.orderUnits), 164, y);
      doc.text(Math.round(m.orderValue).toLocaleString('it-IT'), 180, y);
      y += 4.4;
    }

    if (topBottomAnalysis.orderedGarderobeBlocks.length > 0) {
      y += 4;
      y = await renderTopBottomGarderobeBlocks({
        doc,
        y,
        blocks: topBottomAnalysis.orderedGarderobeBlocks,
        priorityMacro: topBottomAnalysis.recommendedPriorityMacro,
        pdfLang,
        checkSpace: (currY, needed) =>
          ensurePmSpace(doc, currY, needed, marketLabel, pdfLang),
      });
    }
  }

  // Section C — Color Matrix (Macro-Blocks)
  y = ensurePmSpace(doc, y, 50, marketLabel, pdfLang);
  y += 3;
  doc.setFont('times', 'bold');
  doc.setFontSize(12);
  doc.setTextColor(...NAVY_RGB);
  doc.text(
    pdfLang === 'en'
      ? 'C. Color Matrix — Macro-Blocks (Standard vs. Fashion)'
      : 'C. Matrice Colore — Macro-Blocchi (Standard vs. Fashion)',
    14,
    y,
  );
  doc.setDrawColor(...CAMEL_RGB);
  doc.line(14, y + 1.5, 196, y + 1.5);
  y += 7;

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(8.5);
  doc.setTextColor(...ESPRESSO_RGB);
  const tlLabelLines = doc.splitTextToSize(colorAnalysis.trafficLight.label, 182) as string[];
  y = ensurePmSpace(doc, y, tlLabelLines.length * 4.3 + 2, marketLabel, pdfLang);
  doc.text(tlLabelLines, 14, y);
  y += tlLabelLines.length * 4.3 + 0.5;
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8);
  doc.setTextColor(...MUTED_RGB);
  const tlSummaryLines = doc.splitTextToSize(colorAnalysis.trafficLight.summary, 182) as string[];
  y = ensurePmSpace(doc, y, tlSummaryLines.length * 4 + 2, marketLabel, pdfLang);
  doc.text(tlSummaryLines, 14, y);
  y += tlSummaryLines.length * 4 + 1;
  if (colorAnalysis.metalSummary.units > 0 || colorAnalysis.metalSummary.value > 0) {
    const metalText =
      pdfLang === 'en'
        ? `Block 9 (Accessories & Metals - excl. textile %): ${colorAnalysis.metalSummary.units} pcs · EUR ${Math.round(colorAnalysis.metalSummary.value).toLocaleString('en-US')} (${colorAnalysis.metalSummary.colorCount} variants)`
        : `Blocco 9 (Accessori & Metalli - escluso % tessile): ${colorAnalysis.metalSummary.units} pz · EUR ${Math.round(colorAnalysis.metalSummary.value).toLocaleString('it-IT')} (${colorAnalysis.metalSummary.colorCount} varianti)`;
    const metalLines = doc.splitTextToSize(metalText, 182) as string[];
    y = ensurePmSpace(doc, y, metalLines.length * 4 + 2, marketLabel, pdfLang);
    doc.text(metalLines, 14, y);
    y += metalLines.length * 4 + 1;
  }
  y += 1.5;

  doc.setFont('helvetica', 'bold');
  doc.setTextColor(...CAMEL_RGB);
  doc.text(pdfLang === 'en' ? 'MACRO-BLOCK' : 'MACRO-BLOCCO', 14, y);
  doc.text(pdfLang === 'en' ? 'CLASS' : 'CLASSE', 82, y);
  doc.text('VAR.', 112, y);
  doc.text(pdfLang === 'en' ? 'UNITS' : 'PEZZI', 126, y);
  doc.text('BUDGET EUR', 146, y);
  doc.text(pdfLang === 'en' ? '% TEXTILE' : '% TESSILE', 176, y);
  y += 5;

  doc.setFont('helvetica', 'normal');
  doc.setTextColor(...ESPRESSO_RGB);
  for (const b of colorAnalysis.macroBlocks) {
    if (b.units === 0 && b.value === 0) continue;
    y = ensurePmSpace(doc, y, 6, marketLabel, pdfLang);
    const clsText =
      b.classificationState === 'carryover'
        ? 'Standard'
        : b.classificationState === 'fashion'
          ? 'Fashion'
          : b.classificationState === 'mixed'
            ? pdfLang === 'en'
              ? 'Mixed'
              : 'Misto'
            : b.classificationState === 'metal'
              ? pdfLang === 'en'
                ? 'Metals (Excl.)'
                : 'Metalli (Escl.)'
              : pdfLang === 'en'
                ? 'To Classify'
                : 'Da Classificare';
    doc.text(b.title.slice(0, 36), 14, y);
    doc.text(clsText, 82, y);
    doc.text(String(b.colorCount), 112, y);
    doc.text(String(b.units), 126, y);
    doc.text(Math.round(b.value).toLocaleString('it-IT'), 146, y);
    doc.text(
      b.isMetalBlock ? (pdfLang === 'en' ? 'Excl.' : 'Escl.') : `${b.budgetSharePct.toFixed(1)}%`,
      176,
      y,
    );
    y += 4.6;
  }

  // Section C — Depth vs Width & What-If Simulator
  y = ensurePmSpace(doc, y, 52, marketLabel, pdfLang);
  y += 4;
  doc.setFont('times', 'bold');
  doc.setFontSize(12);
  doc.setTextColor(...NAVY_RGB);
  doc.text(
    pdfLang === 'en'
      ? 'D. Depth vs. Width & Broken-Sizes Risk'
      : 'D. Profondita vs. Ampiezza & Rischio Broken Sizes',
    14,
    y,
  );
  doc.setDrawColor(...CAMEL_RGB);
  doc.line(14, y + 1.5, 196, y + 1.5);
  y += 7;

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8.5);
  doc.setTextColor(...ESPRESSO_RGB);
  const whatIfLine1 = doc.splitTextToSize(
    pdfLang === 'en'
      ? `Active What-If Simulator: ${whatIf.cutPercent}% long-tail trim (${whatIf.skusCutCount} SKUs) -> Released budget EUR ${Math.round(whatIf.freedBudget).toLocaleString('en-US')}`
      : `Simulatore What-If attivo: taglio ${whatIf.cutPercent}% coda lunga (${whatIf.skusCutCount} SKU) -> Budget liberato EUR ${Math.round(whatIf.freedBudget).toLocaleString('it-IT')}`,
    182,
  ) as string[];
  y = ensurePmSpace(doc, y, whatIfLine1.length * 4.4 + 2, marketLabel, pdfLang);
  doc.text(whatIfLine1, 14, y);
  y += whatIfLine1.length * 4.4 + 0.8;
  const whatIfLine2 = doc.splitTextToSize(
    pdfLang === 'en'
      ? `Iconics impact: avg depth from ${whatIf.beforeAvgDepthIconic.toFixed(1)} to ${whatIf.afterAvgDepthIconic.toFixed(1)} pcs/size · High-Risk SKUs from ${whatIf.beforeHighRiskCount} to ${whatIf.afterHighRiskCount}`
      : `Impatto sui Capi Iconici: profondita media da ${whatIf.beforeAvgDepthIconic.toFixed(1)} a ${whatIf.afterAvgDepthIconic.toFixed(1)} pz/tg · SKU Alto Rischio da ${whatIf.beforeHighRiskCount} a ${whatIf.afterHighRiskCount}`,
    182,
  ) as string[];
  y = ensurePmSpace(doc, y, whatIfLine2.length * 4.4 + 4, marketLabel, pdfLang);
  doc.text(whatIfLine2, 14, y);
  y += whatIfLine2.length * 4.4 + 3;

  const highRiskList = depthAnalysis.skus.filter((s) => s.risk === 'high').slice(0, 12);
  if (highRiskList.length > 0) {
    y = ensurePmSpace(doc, y, 12, marketLabel, pdfLang);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8);
    doc.setTextColor(...CAMEL_RGB);
    doc.text(pdfLang === 'en' ? 'STYLE / COLOR' : 'MODELLO / COLORE', 14, y);
    doc.text('VAR.', 84, y);
    doc.text(pdfLang === 'en' ? '46/48 (PCS)' : '46/48 (PZ)', 98, y);
    doc.text(pdfLang === 'en' ? 'DEPTH' : 'PROF.', 120, y);
    doc.text(pdfLang === 'en' ? 'RECOMMENDED ACTION' : 'AZIONE CONSIGLIATA', 136, y);
    y += 5;

    doc.setFont('helvetica', 'normal');
    doc.setTextColor(...ESPRESSO_RGB);
    for (const sku of highRiskList) {
      y = ensurePmSpace(doc, y, 6, marketLabel, pdfLang);
      doc.text(`${sku.styleName} · ${sku.colorName}`.slice(0, 34), 14, y);
      doc.text(String(sku.optionVariants), 84, y);
      doc.text(`${sku.size46Qty.toFixed(1)} / ${sku.size48Qty.toFixed(1)}`, 98, y);
      doc.text(`${sku.avgDepthPerSize.toFixed(1)}`, 120, y);
      doc.text(sku.recommendation.slice(0, 34), 136, y);
      y += 4.6;
    }
  }

  forceDownloadPdf(
    doc,
    `garderobe-product-manager-${sanitizeFilenameSlug(marketLabel)}.pdf`,
  );
}

export type PmActiveTabId = 'sizes' | 'topBottom' | 'colors' | 'depth' | 'audit';

export interface ExportPmActiveTabParams {
  activeTab: PmActiveTabId;
  marketLabel: string;
  lang?: PmLang;
  sellOutFileName?: string | null;
  sizeAnalysis: SizeCurveAnalysis;
  selectedSpecLabel?: string;
  topBottomAnalysis: TopBottomRatioAnalysis;
  filteredTopBottomSkus?: TopBottomSkuItem[];
  tbMacroFilter?: string;
  tbSkuSearch?: string;
  colorAnalysis: ColorMatrixAnalysis;
  colorViewMode?: 'blocks' | 'codes';
  colorClassFilter?: string;
  colorSearch?: string;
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
}): Promise<number> {
  const {doc, blocks, priorityMacro, pdfLang, checkSpace} = opts;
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

  const drawContinuationHeader = (gr: string, completeness: number, suffix: string) => {
    doc.setFillColor(247, 243, 235);
    doc.setDrawColor(...CAMEL_RGB);
    doc.setLineWidth(0.25);
    doc.rect(14, y, 182, 6.8, 'FD');
    doc.setFillColor(...NAVY_RGB);
    doc.rect(14, y, 2, 6.8, 'F');
    doc.setFont('times', 'bold');
    doc.setFontSize(8.5);
    doc.setTextColor(...NAVY_RGB);
    doc.text(
      pdfSafe(`GARDEROBE ${gr} (${suffix})`),
      18,
      y + 4.6,
    );
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7.5);
    doc.setTextColor(...GOLD_RGB);
    doc.text(
      pdfSafe(
        pdfLang === 'en'
          ? `Completeness: ${completeness.toFixed(0)}%`
          : `Completezza: ${completeness.toFixed(0)}%`,
      ),
      193,
      y + 4.5,
      {align: 'right'},
    );
    y += 9;
  };

  // Section header
  y = checkSpace(y, 72);
  y += 2;
  doc.setFont('times', 'bold');
  doc.setFontSize(11.5);
  doc.setTextColor(...NAVY_RGB);
  doc.text(
    pdfSafe(
      pdfLang === 'en'
        ? `Garderobe Looks Breakdown & Integration Proposals (${priorityMacro})`
        : `Look per Garderobe & Proposte di Integrazione (${priorityMacro})`,
    ),
    14,
    y,
  );
  doc.setDrawColor(...CAMEL_RGB);
  doc.setLineWidth(0.3);
  doc.line(14, y + 1.5, 196, y + 1.5);
  y += 5.2;

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7.4);
  doc.setTextColor(...MUTED_RGB);
  const introText =
    pdfLang === 'en'
      ? 'Ordered Garderobes sorted by completeness. Within each Garderobe, ordered looks are sorted by completeness followed by remaining looks in collection sequence (items shown with MATCHED/MISSING status). Proposals underneath specify which looks they complete.'
      : 'Garderobe ordinati per completezza. In ogni Garderobe i look ordinati sono disposti per completezza seguiti dagli altri look nella sequenza del file collezione (capi MATCHED/MISSING in sequenza). Sotto compaiono i capi proposti con il look che completano.';
  const introLines = doc.splitTextToSize(pdfSafe(introText), 182) as string[];
  doc.text(introLines, 14, y);
  y += introLines.length * 3.6 + 3;

  // Match GarderobeDetail / exportGarderobePdf 6-card-per-row format cleanly within 14..196mm
  const cardW = 27.5;
  const cardH = 34.5;
  const stepX = 30.8; // 14 + 5*30.8 + 27.5 = 195.5 <= 196
  const rowStepY = 48.5;

  const propW = 89.5;
  const propGapX = 3; // 89.5 + 3 + 89.5 = 182
  const propH = 24;
  const propRowStepY = 26.5;

  for (const blk of blocks) {
    const firstLook = blk.orderedLooks[0];
    const firstCards = firstLook
      ? (firstLook.fotolook ? 1 : 0) + firstLook.items.length
      : 0;
    const firstRows = Math.max(1, Math.ceil(firstCards / 6));
    const minBlockStartH = firstLook
      ? Math.min(230, 13 + 12 + firstRows * rowStepY)
      : 28;
    y = checkSpace(y, minBlockStartH);

    // Detached Garderobe Block Header Card
    doc.setFillColor(247, 243, 235);
    doc.setDrawColor(...CAMEL_RGB);
    doc.setLineWidth(0.35);
    doc.rect(14, y, 182, 10.5, 'FD');
    doc.setFillColor(...NAVY_RGB);
    doc.rect(14, y, 2.5, 10.5, 'F');

    doc.setFont('times', 'bold');
    doc.setFontSize(11);
    doc.setTextColor(...NAVY_RGB);
    doc.text(pdfSafe(`GARDEROBE ${blk.gr}`), 19, y + 6.8);

    const compRgb: [number, number, number] =
      blk.completeness >= 100
        ? MATCHED_GREEN_RGB
        : blk.completeness >= 50
          ? GOLD_RGB
          : [180, 83, 9];
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8.5);
    doc.setTextColor(...compRgb);
    doc.text(
      pdfSafe(
        pdfLang === 'en'
          ? `Completeness: ${blk.completeness.toFixed(0)}%`
          : `Completezza: ${blk.completeness.toFixed(0)}%`,
      ),
      193,
      y + 4.4,
      {align: 'right'},
    );

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6.9);
    doc.setTextColor(...MUTED_RGB);
    doc.text(
      pdfSafe(
        pdfLang === 'en'
          ? `${blk.orderedLooksCount}/${blk.totalLooks} ordered looks · ${blk.completeLooks}/${blk.totalLooks} complete · ${blk.units.toLocaleString('en-US')} pcs`
          : `${blk.orderedLooksCount}/${blk.totalLooks} look ordinati · ${blk.completeLooks}/${blk.totalLooks} completi · ${blk.units.toLocaleString('it-IT')} pz`,
      ),
      193,
      y + 8.6,
      {align: 'right'},
    );

    y += 12.5;

    // 1. All Looks of this Garderobe in GarderobeDetail card format
    for (const lk of blk.orderedLooks) {
      const totalCards = (lk.fotolook ? 1 : 0) + lk.items.length;
      const cardRows = Math.max(1, Math.ceil(totalCards / 6));
      const estimatedLookH =
        11.5 + cardRows * rowStepY + (lk.missingLabels.length > 0 ? 7 : 2);
      const spaceNeeded = estimatedLookH <= 235 ? estimatedLookH : 62;

      const beforeLookY = y;
      y = checkSpace(y, spaceNeeded);
      if (y < beforeLookY) {
        drawContinuationHeader(
          blk.gr,
          blk.completeness,
          pdfLang === 'en' ? 'cont.' : 'continua',
        );
      }

      // Look Header Line (matching image_a5d54e12 / exportGarderobePdf)
      doc.setDrawColor(...SOFT_BORDER_RGB);
      doc.setLineWidth(0.25);
      doc.line(14, y, 196, y);

      const titleY = y + 5.8;
      doc.setFont('times', 'bold');
      doc.setFontSize(12.5);
      doc.setTextColor(...ESPRESSO_RGB);
      const lookTitle = `Look ${lk.look}`;
      doc.text(pdfSafe(lookTitle), 14, titleY);

      const titleW = doc.getTextWidth(lookTitle);
      const statusBadgeLabel = lk.isOrdered
        ? lk.completeness >= 100
          ? pdfLang === 'en'
            ? 'COMPLETE'
            : 'COMPLETO'
          : pdfLang === 'en'
            ? 'ORDERED (PARTIAL)'
            : 'ORDINATO (PARZ.)'
        : pdfLang === 'en'
          ? 'NOT ORDERED'
          : 'NON ORDINATO';
      const badgeColor: [number, number, number] = lk.isOrdered
        ? lk.completeness >= 100
          ? MATCHED_GREEN_RGB
          : GOLD_RGB
        : MUTED_RGB;
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(5.5);
      doc.setTextColor(...badgeColor);
      doc.text(pdfSafe(statusBadgeLabel), 14 + titleW + 3, titleY - 0.3);

      // Right side completeness % + metrics
      doc.setFont('times', 'bold');
      doc.setFontSize(12.5);
      doc.setTextColor(...(lk.completeness >= 100 ? MATCHED_GREEN_RGB : GOLD_RGB));
      doc.text(`${lk.completeness.toFixed(0)}%`, 196, titleY - 0.6, {align: 'right'});

      doc.setFont('helvetica', 'normal');
      doc.setFontSize(6.4);
      doc.setTextColor(...MUTED_RGB);
      doc.text(
        pdfSafe(
          `${lk.apparelMatched}/${lk.apparelTotal} ${pdfLang === 'en' ? 'APPAREL' : 'CAPI'}  ·  ${lk.units} ${pdfLang === 'en' ? 'PCS' : 'PZ'}  ·  EUR ${Math.round(lk.value).toLocaleString('it-IT')}`,
        ),
        196,
        titleY + 3.4,
        {align: 'right'},
      );

      y += 11;

      let x = 14;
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
        doc.setFont('helvetica', 'bold');
        doc.setFontSize(5);
        const badgeW = Math.min(cardW - 2, doc.getTextWidth(badgeText) + 3);
        doc.setFillColor(...GOLD_RGB);
        doc.rect(x, y, badgeW, 3.8, 'F');
        doc.setTextColor(251, 248, 241);
        doc.text(pdfSafe(badgeText), x + 1.4, y + 2.65);

        doc.setFont('times', 'normal');
        doc.setFontSize(7.5);
        doc.setTextColor(...ESPRESSO_RGB);
        doc.text(pdfSafe(`Look ${lk.look}`), x, y + cardH + 3.5);
        doc.setFont('helvetica', 'normal');
        doc.setFontSize(5.5);
        doc.setTextColor(...MUTED_RGB);
        doc.text(pdfSafe(`GR ${lk.gr} · FOTOLOOK`), x, y + cardH + 6.7);

        x += stepX;
      }

      for (const item of lk.items) {
        if (x + cardW > 196.5) {
          x = 14;
          y += rowStepY;
          const beforeWrapY = y;
          y = checkSpace(y, rowStepY + 3);
          if (y < beforeWrapY) {
            drawContinuationHeader(
              blk.gr,
              blk.completeness,
              pdfLang === 'en' ? `Look ${lk.look} cont.` : `Look ${lk.look} cont.`,
            );
          }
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

        const statusText = item.matched ? 'MATCHED' : 'MISSING';
        doc.setFont('helvetica', 'bold');
        doc.setFontSize(5);
        const statusW = doc.getTextWidth(statusText) + 3;
        doc.setFillColor(...(item.matched ? MATCHED_GREEN_RGB : MISSING_RED_RGB));
        doc.rect(x, y, statusW, 3.8, 'F');
        doc.setTextColor(251, 248, 241);
        doc.text(statusText, x + 1.4, y + 2.65);

        const itemLabel = [item.model, item.colorCode].filter(Boolean).join(' - ');
        doc.setFont('times', 'normal');
        doc.setFontSize(7.1);
        doc.setTextColor(...ESPRESSO_RGB);
        const wrappedLines = (doc.splitTextToSize(pdfSafe(itemLabel), cardW) as string[]).slice(0, 2);
        const lineBaseY = y + cardH + 3.5;
        wrappedLines.forEach((line, idx) => {
          doc.text(line, x, lineBaseY + idx * 3);
        });

        const metricY = lineBaseY + Math.max(1, wrappedLines.length) * 3 + 0.3;
        doc.setFont('helvetica', 'normal');
        doc.setFontSize(5.8);
        doc.setTextColor(...GOLD_RGB);
        doc.text(
          pdfSafe(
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
        doc.setFont('helvetica', 'normal');
        doc.setFontSize(6.2);
        doc.setTextColor(...MUTED_RGB);
        const missingLines = (doc.splitTextToSize(pdfSafe(missingText), 182) as string[]).slice(0, 2);
        const beforeMissY = y;
        y = checkSpace(y, missingLines.length * 3.1 + 2.5);
        if (y < beforeMissY) {
          drawContinuationHeader(
            blk.gr,
            blk.completeness,
            pdfLang === 'en' ? 'cont.' : 'continua',
          );
        }
        missingLines.forEach((line, idx) => {
          doc.text(line, 14, y + idx * 3.1);
        });
        y += missingLines.length * 3.1 + 2;
      } else {
        y += 1.5;
      }
    }

    // 2. Proposals exclusively integrating THIS Garderobe (below the looks)
    const minProposalBlockH = blk.proposals.length > 0 ? 9 + propRowStepY : 12;
    const beforePropHdrY = y;
    y = checkSpace(y, minProposalBlockH);
    if (y < beforePropHdrY) {
      drawContinuationHeader(
        blk.gr,
        blk.completeness,
        pdfLang === 'en' ? 'proposals cont.' : 'proposte continua',
      );
    }

    doc.setDrawColor(...SOFT_BORDER_RGB);
    doc.setLineWidth(0.25);
    doc.line(14, y, 196, y);
    y += 4.2;

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(7.5);
    doc.setTextColor(...NAVY_RGB);
    doc.text(
      pdfSafe(
        pdfLang === 'en'
          ? `PROPOSED GARMENTS FOR GARDEROBE ${blk.gr} (${blk.proposals.length})`
          : `CAPI PROPOSTI PER GARDEROBE ${blk.gr} (${blk.proposals.length})`,
      ),
      14,
      y,
    );
    y += 3.5;

    if (blk.proposals.length === 0) {
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(7.1);
      doc.setTextColor(...MUTED_RGB);
      doc.text(
        pdfSafe(
          pdfLang === 'en'
            ? `No additional ${priorityMacro === 'BALANCED' ? 'TOP/BOTTOM' : priorityMacro} garments available in Garderobe ${blk.gr}.`
            : `Nessun capo ${priorityMacro === 'BALANCED' ? 'TOP/BOTTOM' : priorityMacro} integrativo disponibile nel Garderobe ${blk.gr}.`,
        ),
        14,
        y + 1.5,
      );
      y += 6;
    } else {
      for (let i = 0; i < blk.proposals.length; i += 2) {
        const rowProps = blk.proposals.slice(i, i + 2);
        const beforeRowY = y;
        y = checkSpace(y, propRowStepY);
        if (y < beforeRowY) {
          drawContinuationHeader(
            blk.gr,
            blk.completeness,
            pdfLang === 'en' ? 'proposals cont.' : 'proposte continua',
          );
        }

        for (let c = 0; c < rowProps.length; c++) {
          const prop = rowProps[c];
          const px = 14 + c * (propW + propGapX);

          const propBgRgb: [number, number, number] = prop.alreadyOrdered
            ? [246, 244, 240]
            : [253, 252, 249];
          doc.setFillColor(...propBgRgb);
          doc.setDrawColor(...SOFT_BORDER_RGB);
          doc.setLineWidth(0.25);
          doc.rect(px, y, propW, propH, 'FD');

          doc.setFillColor(...(prop.alreadyOrdered ? MUTED_RGB : MATCHED_GREEN_RGB));
          doc.rect(px, y, 1.8, propH, 'F');

          const imgBoxX = px + 3.2;
          const imgBoxY = y + 2;
          const imgBoxW = 14.5;
          const imgBoxH = 20;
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

          const tx = px + 19.5;
          // Line 1: Model name + Macro badge
          doc.setFont('helvetica', 'bold');
          doc.setFontSize(7.3);
          doc.setTextColor(...NAVY_RGB);
          doc.text(pdfSafe(prop.styleName).slice(0, 26), tx, y + 5.0);

          const macroFill: [number, number, number] =
            prop.macroAnalisi === 'TOP' ? NAVY_RGB : CAMEL_RGB;
          doc.setFillColor(...macroFill);
          doc.rect(px + propW - 14.5, y + 2.0, 12.5, 4, 'F');
          doc.setFontSize(5.5);
          doc.setTextColor(251, 248, 241);
          doc.text(prop.macroAnalisi, px + propW - 8.25, y + 4.8, {align: 'center'});

          // Line 2: Code + Subgroup + Color
          doc.setFont('helvetica', 'normal');
          doc.setFontSize(6.3);
          doc.setTextColor(...ESPRESSO_RGB);
          doc.text(
            pdfSafe(`#${prop.styleNumber} · ${prop.sottogruppo} · ${prop.colorLabel}`).slice(0, 44),
            tx,
            y + 9.1,
          );

          // Line 3: Explicit look(s) completed
          doc.setFont('helvetica', 'bold');
          doc.setFontSize(6.3);
          doc.setTextColor(...NAVY_RGB);
          const lookLine =
            !prop.alreadyOrdered && prop.completesLooks.length > 0
              ? `${pdfLang === 'en' ? 'Completes Look' : 'Completa Look'}: ${prop.completesLooks.slice(0, 7).join(', ')}${prop.completesLooks.length > 7 ? ` (+${prop.completesLooks.length - 7})` : ''}`
              : `${pdfLang === 'en' ? 'In Garderobe Look' : 'Presente nei Look'}: ${prop.inLooks.slice(0, 7).join(', ')}${prop.inLooks.length > 7 ? ` (+${prop.inLooks.length - 7})` : ''}`;
          doc.text(pdfSafe(lookLine).slice(0, 48), tx, y + 14.0);

          // Line 4: Purchase status
          doc.setFont('helvetica', 'bold');
          doc.setFontSize(6.0);
          if (prop.alreadyOrdered) {
            doc.setTextColor(...MUTED_RGB);
            doc.text(
              pdfSafe(
                pdfLang === 'en'
                  ? `ALREADY ORDERED (${prop.orderedUnits} pcs) - NOT NEW BUY`
                  : `GIA ORDINATO (${prop.orderedUnits} pz) - NON NUOVO ACQUISTO`,
              ).slice(0, 48),
              tx,
              y + 19.6,
            );
          } else {
            doc.setTextColor(...MATCHED_GREEN_RGB);
            doc.text(
              pdfSafe(
                pdfLang === 'en'
                  ? 'TO ORDER (NEW GARMENT)'
                  : 'DA ORDINARE (NUOVO CAPO)',
              ),
              tx,
              y + 19.6,
            );
          }
        }

        y += propRowStepY;
      }
    }

    // Detached block closing rule + breathing margin
    doc.setDrawColor(...CAMEL_RGB);
    doc.setLineWidth(0.45);
    doc.line(14, y + 1, 196, y + 1);
    y += 7;
  }

  doc.setLineWidth(0.2);
  doc.setTextColor(...ESPRESSO_RGB);
  return y;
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
    topBottomAnalysis,
    filteredTopBottomSkus,
    tbMacroFilter = 'all',
    tbSkuSearch = '',
    colorAnalysis,
    colorViewMode = 'blocks',
    colorClassFilter = 'all',
    colorSearch = '',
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

  const tabTitles: Record<PmActiveTabId, {it: string; en: string; slug: string}> = {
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

  const sectionHeading = tabTitles[activeTab][pdfLang];
  drawPmActiveTabHeader(doc, sectionHeading, marketLabel, pdfLang);
  let y = 37;

  if (activeTab === 'topBottom') {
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
      calc.addTarget !== 'NONE'
        ? 14 + (showRoundAlt ? 5.5 : 0)
        : 0;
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

    // 3. Visual Bar Chart (Order % SKU vs Collection Catalog % SKU)
    y = ensurePmActiveSpace(doc, y, 56, sectionHeading, marketLabel, pdfLang);
    doc.setFont('times', 'bold');
    doc.setFontSize(11.5);
    doc.setTextColor(...NAVY_RGB);
    doc.text(
      pdfLang === 'en'
        ? 'Collection vs. Order Mix by Macro Analisi (% SKUs)'
        : 'Mix Collezione vs. Ordine per Macro Analisi (% SKU)',
      14,
      y,
    );
    // Legend right aligned
    doc.setFillColor(...NAVY_RGB);
    doc.rect(122, y - 3.2, 3.2, 3.2, 'F');
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.2);
    doc.setTextColor(...ESPRESSO_RGB);
    doc.text(pdfLang === 'en' ? 'Active Order (%)' : 'Ordine Attivo (%)', 126.5, y - 0.6);
    doc.setFillColor(...CAMEL_RGB);
    doc.rect(158, y - 3.2, 3.2, 3.2, 'F');
    doc.text(pdfLang === 'en' ? 'Collection (%)' : 'Catalogo (%)', 162.5, y - 0.6);

    doc.setDrawColor(...CAMEL_RGB);
    doc.line(14, y + 1.8, 196, y + 1.8);
    y += 6.5;

    const maxPct = Math.max(
      10,
      ...topBottomAnalysis.macroBreakdown.map((m) =>
        Math.max(m.orderSkuPct, m.catalogSharePct),
      ),
    );
    const barMaxW = 105;
    for (const m of topBottomAnalysis.macroBreakdown) {
      if (m.orderSkus === 0 && m.catalogSkus === 0) continue;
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
      doc.text(`${m.orderSkuPct.toFixed(1)}% (${m.orderSkus})`, 55.5 + ordW, y + 2.3);

      // Catalog bar
      const catW = (m.catalogSharePct / maxPct) * barMaxW;
      doc.setFillColor(...CAMEL_RGB);
      if (catW > 0.3) doc.rect(54, y + 3.2, catW, 2.7, 'F');
      doc.setTextColor(...GOLD_RGB);
      doc.text(`${m.catalogSharePct.toFixed(1)}% (${m.catalogSkus})`, 55.5 + catW, y + 5.5);

      y += 8.2;
    }

    y += 3;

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
    doc.setFontSize(7.2);
    doc.setTextColor(...CAMEL_RGB);
    doc.text('MACRO ANALISI', 14, y);
    doc.text('SKU ORD.', 56, y, {align: 'right'});
    doc.text('% ORD.', 74, y, {align: 'right'});
    doc.text('SKU COLL.', 94, y, {align: 'right'});
    doc.text('% COLL.', 112, y, {align: 'right'});
    doc.text('COPERT.', 130, y, {align: 'right'});
    doc.text('MOD.', 144, y, {align: 'right'});
    doc.text('PEZZI', 160, y, {align: 'right'});
    doc.text('PZ/SKU', 175, y, {align: 'right'});
    doc.text('BUDGET EUR', 196, y, {align: 'right'});
    y += 4.5;

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.6);
    for (const m of topBottomAnalysis.macroBreakdown) {
      if (m.orderSkus === 0 && m.catalogSkus === 0) continue;
      y = ensurePmActiveSpace(doc, y, 5.2, sectionHeading, marketLabel, pdfLang);
      if (m.macro === 'TOP' || m.macro === 'BOTTOM') {
        doc.setFillColor(250, 245, 235);
        doc.rect(14, y - 3.3, 182, 4.6, 'F');
        doc.setFont('helvetica', 'bold');
      } else {
        doc.setFont('helvetica', 'normal');
      }
      doc.setTextColor(...ESPRESSO_RGB);
      doc.text(pdfSafe(m.label), 14, y);
      doc.text(String(m.orderSkus), 56, y, {align: 'right'});
      doc.text(`${m.orderSkuPct.toFixed(1)}%`, 74, y, {align: 'right'});
      doc.text(String(m.catalogSkus), 94, y, {align: 'right'});
      doc.text(`${m.catalogSharePct.toFixed(1)}%`, 112, y, {align: 'right'});
      doc.text(`${m.assortmentCoveragePct.toFixed(1)}%`, 130, y, {align: 'right'});
      doc.text(String(m.orderStyles), 144, y, {align: 'right'});
      doc.text(m.orderUnits.toLocaleString('it-IT'), 160, y, {align: 'right'});
      doc.text(m.avgUnitsPerSku.toFixed(1), 175, y, {align: 'right'});
      doc.text(Math.round(m.orderValue).toLocaleString('it-IT'), 196, y, {align: 'right'});
      y += 4.8;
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
        items: topBottomAnalysis.topSubgroups,
      },
      {
        title: pdfLang === 'en' ? 'BOTTOM Families' : 'Famiglie BOTTOM',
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
      y += 2;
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
  } else if (activeTab === 'sizes') {
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8.5);
    doc.setTextColor(...ESPRESSO_RGB);
    doc.text(
      pdfSafe(
        `${pdfLang === 'en' ? 'Specification' : 'Specifica'}: ${selectedSpecLabel ?? 'All'}  |  ${pdfLang === 'en' ? 'Core 46 (M)' : 'Taglia 46 (M)'}: ${sizeAnalysis.coreSizeActualPct.toFixed(1)}% vs ${sizeAnalysis.coreSizeBenchmarkPct.toFixed(1)}%  |  ${pdfLang === 'en' ? 'Band 44-48' : 'Fascia 44-48'}: ${sizeAnalysis.centralBandActualPct.toFixed(1)}%`,
      ),
      14,
      y,
    );
    y += 7;

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8);
    doc.setTextColor(...CAMEL_RGB);
    const sCols = [14, 38, 66, 98, 132, 168];
    doc.text(pdfLang === 'en' ? 'SIZE' : 'TAGLIA', sCols[0], y);
    doc.text(pdfLang === 'en' ? 'UNITS' : 'PEZZI', sCols[1], y);
    doc.text(pdfLang === 'en' ? 'ORDER %' : 'ORDINE %', sCols[2], y);
    doc.text(pdfLang === 'en' ? 'IDEAL %' : 'IDEALE %', sCols[3], y);
    doc.text(sizeAnalysis.hasSellOutBenchmark ? 'SELL-OUT %' : 'BENCHMARK %', sCols[4], y);
    doc.text('DELTA (pp)', sCols[5], y);
    y += 5;

    doc.setFont('helvetica', 'normal');
    doc.setTextColor(...ESPRESSO_RGB);
    for (const pt of sizeAnalysis.points) {
      y = ensurePmActiveSpace(doc, y, 5.2, sectionHeading, marketLabel, pdfLang);
      doc.text(pdfSafe(pt.sizeLabel), sCols[0], y);
      doc.text(pt.actualUnits.toLocaleString('it-IT'), sCols[1], y);
      doc.text(`${pt.actualPct.toFixed(1)}%`, sCols[2], y);
      doc.text(`${pt.idealPct.toFixed(1)}%`, sCols[3], y);
      doc.text(
        pt.sellOutPct !== null
          ? `${pt.sellOutPct.toFixed(1)}%`
          : `${pt.activeBenchmarkPct.toFixed(1)}%`,
        sCols[4],
        y,
      );
      doc.text(`${pt.deltaPct > 0 ? '+' : ''}${pt.deltaPct.toFixed(1)}`, sCols[5], y);
      y += 4.8;
    }

    y += 4;
    for (const alert of sizeAnalysis.alerts) {
      y = ensurePmActiveSpace(doc, y, 12, sectionHeading, marketLabel, pdfLang);
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(8.2);
      doc.setTextColor(...NAVY_RGB);
      doc.text(pdfSafe(alert.title), 14, y);
      y += 4.2;
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(7.8);
      doc.setTextColor(...MUTED_RGB);
      const wrapped = doc.splitTextToSize(pdfSafe(alert.detail), 182) as string[];
      doc.text(wrapped, 14, y);
      y += wrapped.length * 4 + 2;
    }
  } else if (activeTab === 'colors') {
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(9);
    doc.setTextColor(...NAVY_RGB);
    doc.text(
      pdfSafe(
        `Standard ${colorAnalysis.carryOverPct.toFixed(1)}% / Fashion ${colorAnalysis.fashionPct.toFixed(1)}%  -  ${colorAnalysis.trafficLight.label}`,
      ),
      14,
      y,
    );
    y += 5;
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.8);
    doc.setTextColor(...MUTED_RGB);
    const tlLines = doc.splitTextToSize(pdfSafe(colorAnalysis.trafficLight.summary), 182) as string[];
    doc.text(tlLines, 14, y);
    y += tlLines.length * 4 + 3;

    if (colorViewMode === 'codes') {
      const q = colorSearch.trim().toLowerCase();
      const filteredCodes = colorAnalysis.entries.filter((c) => {
        if (colorClassFilter !== 'all' && c.classification !== colorClassFilter) return false;
        if (!q) return true;
        return (
          c.colorName.toLowerCase().includes(q) ||
          c.colorCode.toLowerCase().includes(q) ||
          c.macroBlockTitle.toLowerCase().includes(q)
        );
      });
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(7.4);
      doc.setTextColor(...CAMEL_RGB);
      doc.text('COLOR CODE (JOOR)', 14, y);
      doc.text('MACRO-BLOCK', 82, y);
      doc.text('CLASS', 132, y);
      doc.text('UNITS', 162, y, {align: 'right'});
      doc.text('BUDGET EUR', 196, y, {align: 'right'});
      y += 4.8;
      doc.setFont('helvetica', 'normal');
      doc.setTextColor(...ESPRESSO_RGB);
      for (const c of filteredCodes) {
        y = ensurePmActiveSpace(doc, y, 4.8, sectionHeading, marketLabel, pdfLang);
        doc.text(pdfSafe(c.colorName).slice(0, 34), 14, y);
        doc.text(pdfSafe(c.macroBlockTitle).slice(0, 24), 82, y);
        doc.text(pdfSafe(c.classification.toUpperCase()), 132, y);
        doc.text(String(c.units), 162, y, {align: 'right'});
        doc.text(Math.round(c.value).toLocaleString('it-IT'), 196, y, {align: 'right'});
        y += 4.4;
      }
    } else {
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(7.5);
      doc.setTextColor(...CAMEL_RGB);
      doc.text('MACRO-BLOCK', 14, y);
      doc.text('CLASS', 92, y);
      doc.text('VAR.', 122, y, {align: 'right'});
      doc.text('UNITS', 142, y, {align: 'right'});
      doc.text('BUDGET EUR', 170, y, {align: 'right'});
      doc.text('% TEXTILE', 196, y, {align: 'right'});
      y += 4.8;
      doc.setFont('helvetica', 'normal');
      doc.setTextColor(...ESPRESSO_RGB);
      for (const b of colorAnalysis.macroBlocks) {
        if (b.units === 0 && b.value === 0) continue;
        y = ensurePmActiveSpace(doc, y, 5, sectionHeading, marketLabel, pdfLang);
        doc.text(pdfSafe(b.title).slice(0, 38), 14, y);
        doc.text(pdfSafe(b.classificationState.toUpperCase()), 92, y);
        doc.text(String(b.colorCount), 122, y, {align: 'right'});
        doc.text(String(b.units), 142, y, {align: 'right'});
        doc.text(Math.round(b.value).toLocaleString('it-IT'), 170, y, {align: 'right'});
        doc.text(b.isMetalBlock ? 'Excl.' : `${b.budgetSharePct.toFixed(1)}%`, 196, y, {
          align: 'right',
        });
        y += 4.6;
      }
    }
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
    `garderobe-${tabTitles[activeTab].slug}-${sanitizeFilenameSlug(marketLabel)}.pdf`,
  );
}

