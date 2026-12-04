import ExcelJS from 'exceljs';
import {jsPDF} from 'jspdf';
import type {
  CollectionAnalysis,
  LookAnalysis,
  OrderRow,
  ReportTableRow,
} from '../types/garderobe';
import type {
  ColorMatrixAnalysis,
  DepthAssortmentAnalysis,
  SizeCurveAnalysis,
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
): Promise<CachedImage | null> {
  const controller =
    typeof AbortController !== 'undefined' ? new AbortController() : null;
  const timer = controller ? setTimeout(() => controller.abort(), 8000) : null;
  try {
    const res = await fetch(
      url,
      controller ? {signal: controller.signal} : undefined,
    );
    if (!res.ok) return null;
    const blob = await res.blob();
    if (!blob.type.startsWith('image/')) return null;

    // Downscale and JPEG-compress every photo so exported PDFs stay lightweight yet crisp
    const normalized = await normalizeBlobForPdf(blob, alias);
    if (normalized) return normalized;

    const isJpeg = blob.type.includes('jpeg') || blob.type.includes('jpg');
    const isPng = blob.type.includes('png');
    if (!isPng && !isJpeg) return null;
    const buffer = await blob.arrayBuffer();
    const dataUrl = await new Promise<string | null>((resolve) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result));
      reader.onerror = () => resolve(null);
      reader.readAsDataURL(blob);
    });
    if (!dataUrl) return null;
    const dims = await readImageDimensions(blob, dataUrl);
    return {
      dataUrl,
      buffer,
      extension: isPng ? 'png' : 'jpeg',
      width: dims.width,
      height: dims.height,
      alias,
      placeholder: false,
    };
  } catch {
    return null;
  } finally {
    if (timer) clearTimeout(timer);
  }
}

async function fetchImageAsset(src: string): Promise<CachedImage> {
  const alias = makeImageAlias(src);
  if (src.startsWith('/')) {
    const directLocal = await fetchBlobAsCachedImage(src, alias);
    if (directLocal) return directLocal;
  }
  const proxied = getDisplayImageUrl(src);
  const fromProxy = await fetchBlobAsCachedImage(proxied, alias);
  if (fromProxy) return fromProxy;
  if (proxied !== src) {
    const fromDirect = await fetchBlobAsCachedImage(src, alias);
    if (fromDirect) return fromDirect;
  }
  return PLACEHOLDER_IMAGE;
}

export function loadImageAsset(src: string): Promise<CachedImage> {
  if (!src) return Promise.resolve(PLACEHOLDER_IMAGE);
  const existing = imageCache.get(src);
  if (existing) return existing;
  const promise = fetchImageAsset(src);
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
  const urlList = [...urlsToLoad];
  const BATCH_SIZE = 10;
  for (let i = 0; i < urlList.length; i += BATCH_SIZE) {
    await Promise.all(urlList.slice(i, i + BATCH_SIZE).map((u) => loadImageAsset(u)));
  }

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
    row.getCell('units').value = ord.units;
    row.getCell('value').value = ord.value;
    await embedWorkbookImage(wb, orderSheet, ordRowIdx, ord.image);
    ordRowIdx++;
  }
  orderSheet.getColumn(9).numFmt = '#,##0.00 "€"';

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
  colorAnalysis: ColorMatrixAnalysis;
  depthAnalysis: DepthAssortmentAnalysis;
  whatIf: WhatIfSimulationResult;
  sellOutFileName?: string | null;
  lang?: PmLang;
}) {
  const {
    marketLabel,
    sizeAnalysis,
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

  // Section B — Color Matrix (Macro-Blocks)
  y = ensurePmSpace(doc, y, 50, marketLabel, pdfLang);
  y += 3;
  doc.setFont('times', 'bold');
  doc.setFontSize(12);
  doc.setTextColor(...NAVY_RGB);
  doc.text(
    pdfLang === 'en'
      ? 'B. Color Matrix — Macro-Blocks (Standard vs. Fashion)'
      : 'B. Matrice Colore — Macro-Blocchi (Standard vs. Fashion)',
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
      ? 'C. Depth vs. Width & Broken-Sizes Risk'
      : 'C. Profondita vs. Ampiezza & Rischio Broken Sizes',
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

