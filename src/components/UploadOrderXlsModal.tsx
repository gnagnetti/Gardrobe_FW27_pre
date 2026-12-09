import {useEffect, useRef, useState} from 'react';
import JSZip from 'jszip';
import {
  AlertTriangle,
  Archive,
  CheckCircle2,
  FileSpreadsheet,
  Upload,
  User,
  X,
} from 'lucide-react';
import {formatEuroExact, inspectOrderFilePreview} from '../lib/parsers';
import {
  Button,
  Dialog,
  DialogContent,
  DialogHeader,
  DialogTitle,
  cn,
} from './ui/Primitives';

const ACCEPTED_EXTENSIONS = '.xls,.xlsx,.csv,.zip';
const MAX_FILES = 6;
const MAX_UNCOMPRESSED_ENTRY_BYTES = 80 * 1024 * 1024;
const GENERIC_ARCHIVE_NAME_RE =
  /^(?:archive|archivio|orders?|ordini|files?|export|joor|download|bundle|pack|dati|data|fw\d+|ss\d+|pre|main)$/i;

interface SlotEntry {
  file: File;
  detectedCustomer: string;
  fileRows: number;
  units: number;
  value: number;
  declaredUnits: number | null;
  declaredValue: number | null;
  declaredMatch: boolean | null;
  valueSource?: string;
  verificationAttempts?: number;
  previewError?: string;
}

type OrderSlotTuple = [
  SlotEntry | null,
  SlotEntry | null,
  SlotEntry | null,
  SlotEntry | null,
  SlotEntry | null,
  SlotEntry | null,
];
const EMPTY_SLOTS: OrderSlotTuple = [null, null, null, null, null, null];

export interface UploadOrderImportOptions {
  customerName?: string;
  overrideCustomerName?: boolean;
}

function formatFileSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function isSupportedOrderFileName(name: string): boolean {
  const lower = name.toLowerCase();
  return (
    lower.endsWith('.xls') ||
    lower.endsWith('.xlsx') ||
    lower.endsWith('.csv')
  );
}

function isZipFile(file: File): boolean {
  return file.name.toLowerCase().endsWith('.zip');
}

function getSafeZipBasename(entryPath: string): string | null {
  const normalized = entryPath.replace(/\\/g, '/').trim();
  if (!normalized || normalized.startsWith('__MACOSX/')) return null;
  const parts = normalized.split('/').filter(Boolean);
  if (parts.length === 0) return null;
  if (parts.some((p) => p === '..' || p === '.')) return null;
  const base = parts[parts.length - 1];
  if (!base || base.startsWith('.') || base.startsWith('._')) return null;
  return base;
}

function inferOrderMimeType(name: string): string {
  const lower = name.toLowerCase();
  if (lower.endsWith('.csv')) return 'text/csv';
  if (lower.endsWith('.xlsx')) {
    return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  }
  if (lower.endsWith('.xls')) return 'application/vnd.ms-excel';
  return 'application/octet-stream';
}

function deriveFallbackCustomerFromArchiveName(zipName?: string): string {
  if (!zipName) return '';
  const cleaned = zipName
    .replace(/\.zip$/i, '')
    .replace(/__\d+__[a-f0-9]+$/i, '')
    .replace(/\(\d+\)$/g, '')
    .replace(/[_-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!cleaned || GENERIC_ARCHIVE_NAME_RE.test(cleaned)) return '';
  return cleaned;
}

function summarizeDetectedCustomers(slots: OrderSlotTuple): string {
  const unique = Array.from(
    new Set(
      slots
        .map((s) => s?.detectedCustomer.trim() || '')
        .filter(Boolean),
    ),
  );
  if (unique.length === 0) return '';
  if (unique.length === 1) return unique[0];
  return unique.join(', ');
}

function hasDraggedFiles(dt: DataTransfer | null): boolean {
  if (!dt) return false;
  if (dt.types && Array.from(dt.types).includes('Files')) return true;
  return dt.files.length > 0;
}

export function UploadOrderXlsModal({
  open,
  onOpenChange,
  onImportFiles,
}: {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  onImportFiles: (
    files: File[],
    options?: UploadOrderImportOptions,
  ) => Promise<void>;
}) {
  const [slots, setSlots] = useState<OrderSlotTuple>(EMPTY_SLOTS);
  const [customerName, setCustomerName] = useState('');
  const [customerDirty, setCustomerDirty] = useState(false);
  const [busy, setBusy] = useState(false);
  const [extractingZip, setExtractingZip] = useState(false);
  const [zipNotice, setZipNotice] = useState<string | null>(null);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [dragSlot, setDragSlot] = useState<number | null>(null);
  const [modalDragActive, setModalDragActive] = useState(false);
  const modalDragDepthRef = useRef(0);
  const sessionIdRef = useRef(0);
  const dropZoneInputRef = useRef<HTMLInputElement>(null);
  const inputRefs = [
    useRef<HTMLInputElement>(null),
    useRef<HTMLInputElement>(null),
    useRef<HTMLInputElement>(null),
    useRef<HTMLInputElement>(null),
    useRef<HTMLInputElement>(null),
    useRef<HTMLInputElement>(null),
  ];

  useEffect(() => {
    if (!open) {
      sessionIdRef.current += 1;
      setSlots(EMPTY_SLOTS);
      setCustomerName('');
      setCustomerDirty(false);
      setBusy(false);
      setExtractingZip(false);
      setZipNotice(null);
      setErrorMsg(null);
      setDragSlot(null);
      setModalDragActive(false);
      modalDragDepthRef.current = 0;
      return;
    }

    const preventWindowDrag = (e: DragEvent) => {
      if (hasDraggedFiles(e.dataTransfer)) {
        e.preventDefault();
      }
    };
    const clearDragStateOnWindowEnd = () => {
      modalDragDepthRef.current = 0;
      setModalDragActive(false);
      setDragSlot(null);
    };
    window.addEventListener('dragover', preventWindowDrag);
    window.addEventListener('drop', preventWindowDrag);
    window.addEventListener('drop', clearDragStateOnWindowEnd);
    window.addEventListener('dragend', clearDragStateOnWindowEnd);
    return () => {
      window.removeEventListener('dragover', preventWindowDrag);
      window.removeEventListener('drop', preventWindowDrag);
      window.removeEventListener('drop', clearDragStateOnWindowEnd);
      window.removeEventListener('dragend', clearDragStateOnWindowEnd);
    };
  }, [open]);

  const activeEntries = slots.filter((s): s is SlotEntry => s !== null);
  const activeFiles = activeEntries.map((s) => s.file);
  const detectedCustomerSummary = summarizeDetectedCustomers(slots);
  const totalPreviewRows = activeEntries.reduce((s, e) => s + e.fileRows, 0);
  const totalPreviewUnits = activeEntries.reduce((s, e) => s + e.units, 0);
  const totalPreviewValue = activeEntries.reduce((s, e) => s + e.value, 0);
  const declaredMismatchSlots = activeEntries.filter(
    (e) => e.declaredMatch === false,
  );
  const previewErrorSlots = activeEntries.filter((e) => Boolean(e.previewError));

  const assignFiles = async (
    incoming: FileList | File[],
    targetSlotIdx: number | null,
  ) => {
    const picked = Array.from(incoming);
    if (!picked.length || busy || extractingZip) return;

    const currentSession = sessionIdRef.current;
    const expanded: Array<{file: File; archiveName?: string}> = [];
    const zipNames: string[] = [];

    for (const f of picked) {
      if (!isSupportedOrderFileName(f.name) && !isZipFile(f)) {
        setErrorMsg(
          `Formato non supportato per "${f.name}". Usa file .xls, .xlsx, .csv o .zip.`,
        );
        return;
      }
    }

    const hasZip = picked.some(isZipFile);
    if (hasZip) {
      setExtractingZip(true);
    }
    setErrorMsg(null);
    setZipNotice(null);

    try {
      for (const f of picked) {
        if (!isZipFile(f)) {
          expanded.push({file: f});
          continue;
        }

        zipNames.push(f.name);
        let zip: JSZip;
        try {
          zip = await JSZip.loadAsync(await f.arrayBuffer());
        } catch {
          if (sessionIdRef.current !== currentSession) return;
          setErrorMsg(`Impossibile aprire l'archivio ZIP "${f.name}".`);
          return;
        }

        const candidateEntries: Array<{
          entryPath: string;
          basename: string;
          obj: JSZip.JSZipObject;
        }> = [];
        zip.forEach((relativePath, zipEntry) => {
          if (zipEntry.dir) return;
          const basename = getSafeZipBasename(relativePath);
          if (!basename || !isSupportedOrderFileName(basename)) return;
          candidateEntries.push({
            entryPath: relativePath,
            basename,
            obj: zipEntry,
          });
        });

        candidateEntries.sort((a, b) =>
          a.entryPath.localeCompare(b.entryPath, undefined, {
            numeric: true,
            sensitivity: 'base',
          }),
        );

        if (candidateEntries.length === 0) {
          if (sessionIdRef.current !== currentSession) return;
          setErrorMsg(
            `Nessun file .xls, .xlsx o .csv valido trovato in "${f.name}".`,
          );
          return;
        }

        for (const item of candidateEntries) {
          const bytes = await item.obj.async('uint8array');
          if (bytes.byteLength > MAX_UNCOMPRESSED_ENTRY_BYTES) {
            if (sessionIdRef.current !== currentSession) return;
            setErrorMsg(
              `Il file "${item.basename}" nell'archivio supera il limite consentito.`,
            );
            return;
          }
          const extractedFile = new File(
            [Uint8Array.from(bytes)],
            item.basename,
            {
              type: inferOrderMimeType(item.basename),
            },
          );
          expanded.push({file: extractedFile, archiveName: f.name});
        }
      }

      if (sessionIdRef.current !== currentSession) return;

      const resolvedEntries: SlotEntry[] = await Promise.all(
        expanded.slice(0, MAX_FILES).map(async ({file, archiveName}) => {
          const preview = await inspectOrderFilePreview(file, archiveName);
          let detected = preview.customerName;
          if (!detected && archiveName) {
            detected = deriveFallbackCustomerFromArchiveName(archiveName);
          }
          return {
            file,
            detectedCustomer: detected,
            fileRows: preview.fileRows,
            units: preview.units,
            value: preview.value,
            declaredUnits: preview.declaredUnits,
            declaredValue: preview.declaredValue,
            declaredMatch: preview.declaredMatch,
            valueSource: preview.valueSource,
            verificationAttempts: preview.verificationAttempts,
            previewError: preview.error,
          };
        }),
      );

      if (sessionIdRef.current !== currentSession) return;

      if (expanded.length > MAX_FILES) {
        setZipNotice(
          `${hasZip ? 'Estratti' : 'Selezionati'} ${expanded.length} file: caricati i primi ${MAX_FILES} negli slot File 1–${MAX_FILES}.`,
        );
      } else if (zipNames.length > 0) {
        setZipNotice(
          `Archivio ZIP estratto (${resolvedEntries.length} ${resolvedEntries.length === 1 ? 'file caricato' : 'file caricati'} in File 1–${MAX_FILES}).`,
        );
      }

      setSlots((prev) => {
        const next: OrderSlotTuple = [...prev] as OrderSlotTuple;

        // Drop/select on a specific slot with 1 file replaces that slot directly
        if (targetSlotIdx !== null && resolvedEntries.length === 1) {
          next[targetSlotIdx] = resolvedEntries[0];
        } else if (targetSlotIdx === null) {
          // Drop on general dropzone / modal (or multi-file ZIP): fill empty slots first, then overwrite from slot 0
          let replaceCursor = 0;
          for (const entry of resolvedEntries) {
            const emptyIdx = next.findIndex((s) => s === null);
            if (emptyIdx >= 0) {
              next[emptyIdx] = entry;
            } else {
              next[replaceCursor % MAX_FILES] = entry;
              replaceCursor++;
            }
          }
        } else {
          // Multiple files (e.g. a ZIP) dropped onto a specific slot: start at targetSlotIdx, then fill empty slots
          const usedSlots = new Set<number>();
          let wrapCursor = targetSlotIdx;
          for (let i = 0; i < resolvedEntries.length; i++) {
            const entry = resolvedEntries[i];
            if (i === 0) {
              next[targetSlotIdx] = entry;
              usedSlots.add(targetSlotIdx);
              continue;
            }
            const emptyAfter = next.findIndex(
              (s, idx) =>
                s === null && idx > targetSlotIdx && !usedSlots.has(idx),
            );
            const emptyAny =
              emptyAfter >= 0
                ? emptyAfter
                : next.findIndex((s, idx) => s === null && !usedSlots.has(idx));
            if (emptyAny >= 0) {
              next[emptyAny] = entry;
              usedSlots.add(emptyAny);
            } else {
              wrapCursor = (wrapCursor + 1) % MAX_FILES;
              next[wrapCursor] = entry;
              usedSlots.add(wrapCursor);
            }
          }
        }

        if (!customerDirty) {
          const autoCustomer = summarizeDetectedCustomers(next);
          if (autoCustomer) {
            setCustomerName(autoCustomer);
          }
        }

        return next;
      });
    } finally {
      if (sessionIdRef.current === currentSession) {
        setExtractingZip(false);
      }
    }
  };

  const clearSlot = (slotIdx: number) => {
    setErrorMsg(null);
    setZipNotice(null);
    setSlots((prev) => {
      const next: OrderSlotTuple = [...prev] as OrderSlotTuple;
      next[slotIdx] = null;
      if (!customerDirty) {
        setCustomerName(summarizeDetectedCustomers(next));
      }
      return next;
    });
  };

  const resetDragStates = () => {
    modalDragDepthRef.current = 0;
    setModalDragActive(false);
    setDragSlot(null);
  };

  const handleSubmit = async () => {
    if (!activeFiles.length || busy || extractingZip) return;
    setBusy(true);
    setErrorMsg(null);
    try {
      const trimmedCustomer = customerName.trim();
      await onImportFiles(activeFiles, {
        customerName: trimmedCustomer || undefined,
        overrideCustomerName: customerDirty && Boolean(trimmedCustomer),
      });
      onOpenChange(false);
    } catch (err) {
      setErrorMsg(
        err instanceof Error
          ? err.message
          : 'Impossibile elaborare i file selezionati.',
      );
    } finally {
      setBusy(false);
    }
  };

  const isDisabled = busy || extractingZip;

  return (
    <Dialog open={open} onOpenChange={(next) => !isDisabled && onOpenChange(next)}>
      <DialogContent
        className={cn(
          'max-h-[92vh] max-w-xl overflow-y-auto border-border bg-background p-6 transition-all',
          modalDragActive && 'border-gold ring-2 ring-gold/40',
        )}
        onDragEnter={(e) => {
          if (!hasDraggedFiles(e.dataTransfer)) return;
          e.preventDefault();
          modalDragDepthRef.current += 1;
          setModalDragActive(true);
        }}
        onDragOver={(e) => {
          if (!hasDraggedFiles(e.dataTransfer)) return;
          e.preventDefault();
          e.dataTransfer.dropEffect = 'copy';
          if (!modalDragActive) setModalDragActive(true);
        }}
        onDragLeave={(e) => {
          if (!hasDraggedFiles(e.dataTransfer)) return;
          e.preventDefault();
          modalDragDepthRef.current = Math.max(0, modalDragDepthRef.current - 1);
          if (modalDragDepthRef.current === 0) {
            setModalDragActive(false);
            setDragSlot(null);
          }
        }}
        onDrop={(e) => {
          e.preventDefault();
          const files = e.dataTransfer?.files;
          resetDragStates();
          if (files?.length) {
            void assignFiles(files, null);
          }
        }}
      >
        <DialogHeader className="pr-8">
          <p className="eyebrow">JOOR Excel Order · Multi-File Merge</p>
          <DialogTitle className="font-display text-3xl">
            Upload Order xls
          </DialogTitle>
        </DialogHeader>

        <p className="text-sm text-muted-foreground">
          Carica <span className="font-medium text-foreground">1 file</span>, fino a{' '}
          <span className="font-medium text-foreground">{MAX_FILES} file</span> (.xls,
          .xlsx, .csv) oppure un archivio{' '}
          <span className="font-medium text-foreground">.zip</span>: i file
          estratti verranno caricati automaticamente in File 1–{MAX_FILES}.
        </p>

        {/* Dedicated multi-file & ZIP drag-and-drop zone */}
        <input
          ref={dropZoneInputRef}
          type="file"
          accept={ACCEPTED_EXTENSIONS}
          multiple
          hidden
          onChange={(e) => {
            if (e.target.files?.length) {
              void assignFiles(e.target.files, null);
            }
            e.target.value = '';
          }}
        />
        <button
          type="button"
          disabled={isDisabled}
          onClick={() => dropZoneInputRef.current?.click()}
          className={cn(
            'flex w-full cursor-pointer flex-col items-center justify-center gap-1.5 rounded-md border-2 border-dashed px-4 py-4 text-center transition-colors disabled:cursor-not-allowed',
            modalDragActive && dragSlot === null
              ? 'border-gold bg-gold/10 text-foreground'
              : 'border-border bg-card/50 text-muted-foreground hover:border-gold/70 hover:bg-card',
          )}
        >
          {extractingZip ? (
            <Archive className="h-5 w-5 animate-pulse text-gold" />
          ) : (
            <Upload
              className={cn(
                'h-5 w-5 transition-transform',
                modalDragActive && dragSlot === null
                  ? 'scale-110 text-gold'
                  : 'text-gold/80',
              )}
            />
          )}
          <span className="text-xs font-medium uppercase tracking-[0.14em] text-foreground">
            {extractingZip
              ? 'Estrazione archivio ZIP in corso…'
              : modalDragActive && dragSlot === null
                ? 'Rilascia qui i file o l’archivio ZIP'
                : `Trascina e rilascia qui da 1 a ${MAX_FILES} file o un .zip`}
          </span>
          <span className="text-xs text-muted-foreground">
            oppure clicca per selezionare file .xls / .xlsx / .csv / .zip
          </span>
        </button>

        {/* Customer Name field: auto-filled from loaded/unzipped files and editable */}
        <div className="rounded-md border border-border bg-card/60 px-3.5 py-2.5">
          <div className="mb-1 flex items-center justify-between gap-2">
            <label
              htmlFor="upload-order-customer-name"
              className="flex items-center gap-1.5 text-[11px] font-medium uppercase tracking-[0.14em] text-muted-foreground"
            >
              <User className="h-3.5 w-3.5 text-gold" />
              Nome cliente
            </label>
            {customerDirty && detectedCustomerSummary && (
              <button
                type="button"
                disabled={isDisabled}
                onClick={() => {
                  setCustomerDirty(false);
                  setCustomerName(detectedCustomerSummary);
                }}
                className="text-[11px] text-gold underline-offset-2 hover:underline disabled:opacity-50"
              >
                Ripristina rilevato ({detectedCustomerSummary})
              </button>
            )}
          </div>
          <input
            id="upload-order-customer-name"
            type="text"
            value={customerName}
            disabled={isDisabled}
            onChange={(e) => {
              setCustomerDirty(true);
              setCustomerName(e.target.value);
            }}
            placeholder="Inserisci o verifica il nome del cliente (es. Ab Modeks Sia)"
            className="w-full rounded-sm border border-border bg-background px-2.5 py-1.5 text-sm text-foreground placeholder:text-muted-foreground/70 focus:border-gold focus:outline-none"
          />
        </div>

        <div className="space-y-2.5">
          {[0, 1, 2, 3, 4, 5].map((idx) => {
            const entry = slots[idx];
            const file = entry?.file ?? null;
            const isPrimary = idx === 0;
            return (
              <div key={idx}>
                <input
                  ref={inputRefs[idx]}
                  type="file"
                  accept={ACCEPTED_EXTENSIONS}
                  multiple
                  hidden
                  onChange={(e) => {
                    if (e.target.files?.length) {
                      void assignFiles(e.target.files, idx);
                    }
                    e.target.value = '';
                  }}
                />
                <div
                  onDragEnter={(e) => {
                    if (!hasDraggedFiles(e.dataTransfer)) return;
                    e.preventDefault();
                    setDragSlot(idx);
                  }}
                  onDragOver={(e) => {
                    if (!hasDraggedFiles(e.dataTransfer)) return;
                    e.preventDefault();
                    e.stopPropagation();
                    e.dataTransfer.dropEffect = 'copy';
                    if (dragSlot !== idx) setDragSlot(idx);
                    if (!modalDragActive) setModalDragActive(true);
                  }}
                  onDragLeave={(e) => {
                    if (!e.currentTarget.contains(e.relatedTarget as Node | null)) {
                      setDragSlot((curr) => (curr === idx ? null : curr));
                    }
                  }}
                  onDrop={(e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    const files = e.dataTransfer?.files;
                    resetDragStates();
                    if (files?.length) {
                      void assignFiles(files, idx);
                    }
                  }}
                  className={cn(
                    'flex items-center justify-between gap-3 rounded-md border px-4 py-3 transition-colors',
                    file
                      ? 'border-gold/70 bg-card'
                      : 'border-dashed border-border bg-background/60 hover:border-gold/60',
                    dragSlot === idx && 'border-gold bg-gold/10 ring-1 ring-gold/40',
                  )}
                >
                  <button
                    type="button"
                    disabled={isDisabled}
                    onClick={() => inputRefs[idx].current?.click()}
                    className="flex min-w-0 flex-1 cursor-pointer items-center gap-3 text-left disabled:cursor-not-allowed"
                  >
                    <div
                      className={cn(
                        'flex h-9 w-9 shrink-0 items-center justify-center rounded-sm border',
                        file
                          ? 'border-gold/40 bg-gold/10 text-gold'
                          : 'border-border bg-secondary/50 text-muted-foreground',
                      )}
                    >
                      {file ? (
                        <FileSpreadsheet className="h-4 w-4" />
                      ) : (
                        <Upload className="h-4 w-4" />
                      )}
                    </div>
                    <div className="min-w-0 flex-1">
                      <p className="text-[11px] font-medium uppercase tracking-[0.14em] text-muted-foreground">
                        File {idx + 1} · {isPrimary ? 'Principale' : 'Opzionale'}
                      </p>
                      {file ? (
                        <>
                          <p className="truncate text-sm font-medium text-foreground">
                            {file.name}{' '}
                            <span className="ml-1 text-xs font-normal text-muted-foreground">
                              ({formatFileSize(file.size)})
                            </span>
                          </p>
                          {(entry?.detectedCustomer || (customerDirty && customerName.trim())) && (
                            <p className="truncate text-xs text-gold">
                              Cliente:{' '}
                              {customerDirty && customerName.trim()
                                ? customerName.trim()
                                : entry?.detectedCustomer}
                            </p>
                          )}
                          {entry && (
                            entry.previewError ? (
                              <p className="mt-0.5 truncate text-[11px] text-destructive">
                                Errore lettura: {entry.previewError}
                              </p>
                            ) : (
                              <p className="mt-0.5 flex flex-wrap items-center gap-x-2 gap-y-0.5 text-[11px] text-muted-foreground tabular-nums">
                                <span>
                                  {entry.fileRows} righe ·{' '}
                                  <strong className="text-foreground">
                                    {entry.units.toLocaleString('it-IT')} pz
                                  </strong>{' '}
                                  ·{' '}
                                  <strong className="text-foreground">
                                    {formatEuroExact(entry.value)}
                                  </strong>
                                </span>
                                {entry.declaredMatch === true && (
                                  <span className="inline-flex items-center gap-0.5 text-emerald-700">
                                    <CheckCircle2 className="h-3 w-3" />
                                    Totale file verificato
                                    {entry.valueSource ? ` (${entry.valueSource})` : ''}
                                  </span>
                                )}
                                {entry.declaredMatch === null && entry.valueSource && (
                                  <span className="inline-flex items-center gap-0.5 text-muted-foreground">
                                    Colonna: {entry.valueSource}
                                  </span>
                                )}
                                {entry.declaredMatch === false && (
                                  <span className="inline-flex items-center gap-0.5 text-amber-700">
                                    <AlertTriangle className="h-3 w-3" />
                                    Dichiarato nel file:{' '}
                                    {entry.declaredUnits !== null
                                      ? `${entry.declaredUnits.toLocaleString('it-IT')} pz`
                                      : ''}
                                    {entry.declaredUnits !== null && entry.declaredValue !== null
                                      ? ' / '
                                      : ''}
                                    {entry.declaredValue !== null
                                      ? formatEuroExact(entry.declaredValue)
                                      : ''}
                                    {entry.declaredUnits === null && entry.declaredValue === null
                                      ? '—'
                                      : ''}
                                  </span>
                                )}
                              </p>
                            )
                          )}
                        </>
                      ) : (
                        <p className="truncate text-sm text-muted-foreground">
                          Clicca o trascina qui un file .xls / .xlsx / .csv / .zip
                        </p>
                      )}
                    </div>
                  </button>

                  {file ? (
                    <button
                      type="button"
                      disabled={isDisabled}
                      onClick={() => clearSlot(idx)}
                      aria-label={`Rimuovi file ${idx + 1}`}
                      className="inline-flex h-7 w-7 shrink-0 cursor-pointer items-center justify-center rounded-sm text-muted-foreground transition-colors hover:bg-secondary hover:text-foreground disabled:opacity-50"
                    >
                      <X className="h-4 w-4" />
                    </button>
                  ) : (
                    <Button
                      type="button"
                      variant="outline"
                      size="sm"
                      disabled={isDisabled}
                      onClick={() => inputRefs[idx].current?.click()}
                    >
                      Scegli
                    </Button>
                  )}
                </div>
              </div>
            );
          })}
        </div>

        {zipNotice && !errorMsg && (
          <div className="rounded-md border border-gold/40 bg-gold/10 px-3 py-2 text-xs text-foreground">
            {zipNotice}
          </div>
        )}

        {errorMsg && (
          <div className="rounded-md border border-destructive/40 bg-destructive/10 px-3 py-2 text-xs text-destructive">
            {errorMsg}
          </div>
        )}

        {activeEntries.length > 0 && (
          <div
            className={cn(
              'rounded-md border px-3.5 py-2.5 text-xs tabular-nums',
              previewErrorSlots.length > 0 || declaredMismatchSlots.length > 0
                ? 'border-amber-300 bg-amber-50/70 text-amber-950'
                : 'border-emerald-300 bg-emerald-50/60 text-emerald-950',
            )}
          >
            <div className="flex flex-wrap items-center justify-between gap-2">
              <span className="font-medium">
                Totale file allegati ({activeEntries.length}):{' '}
                {totalPreviewRows.toLocaleString('it-IT')} righe ·{' '}
                {totalPreviewUnits.toLocaleString('it-IT')} pz ·{' '}
                {formatEuroExact(totalPreviewValue)}
              </span>
              {previewErrorSlots.length === 0 &&
                declaredMismatchSlots.length === 0 && (
                  <span className="inline-flex items-center gap-1 font-medium text-emerald-800">
                    <CheckCircle2 className="h-3.5 w-3.5" />
                    Base di controllo pronta
                  </span>
                )}
            </div>
            {declaredMismatchSlots.length > 0 && (
              <p className="mt-1 text-[11px] text-amber-800">
                Nota: la riga Totale interna differisce dalla somma righe in:{' '}
                {declaredMismatchSlots.map((s) => s.file.name).join(', ')}.
              </p>
            )}
          </div>
        )}

        <div className="mt-2 flex items-center justify-between gap-3 border-t border-border pt-4">
          <p className="text-xs text-muted-foreground tabular-nums">
            {activeFiles.length === 0
              ? 'Nessun file selezionato'
              : activeFiles.length === 1
                ? '1 file pronto per importazione'
                : `${activeFiles.length} file pronti · verranno uniti in un unico database`}
          </p>
          <div className="flex items-center gap-2">
            <Button
              type="button"
              variant="outline"
              disabled={isDisabled}
              onClick={() => onOpenChange(false)}
            >
              Annulla
            </Button>
            <Button
              type="button"
              disabled={activeFiles.length === 0 || isDisabled}
              onClick={() => void handleSubmit()}
            >
              {busy
                ? 'Importazione…'
                : activeFiles.length > 1
                  ? `Unisci e Analizza (${activeFiles.length})`
                  : 'Importa e Analizza'}
            </Button>
          </div>
        </div>
      </DialogContent>
    </Dialog>
  );
}
