import {useEffect, useRef, useState} from 'react';
import {FileSpreadsheet, Upload, X} from 'lucide-react';
import {
  Button,
  Dialog,
  DialogContent,
  DialogHeader,
  DialogTitle,
  cn,
} from './ui/Primitives';

const ACCEPTED_EXTENSIONS = '.xls,.xlsx,.csv';
const MAX_FILES = 4;
type OrderSlotTuple = [File | null, File | null, File | null, File | null];
const EMPTY_SLOTS: OrderSlotTuple = [null, null, null, null];

function formatFileSize(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function isSupportedOrderFile(file: File): boolean {
  const lower = file.name.toLowerCase();
  return (
    lower.endsWith('.xls') ||
    lower.endsWith('.xlsx') ||
    lower.endsWith('.csv')
  );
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
  onImportFiles: (files: File[]) => Promise<void>;
}) {
  const [slots, setSlots] = useState<OrderSlotTuple>(EMPTY_SLOTS);
  const [busy, setBusy] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [dragSlot, setDragSlot] = useState<number | null>(null);
  const [modalDragActive, setModalDragActive] = useState(false);
  const modalDragDepthRef = useRef(0);
  const dropZoneInputRef = useRef<HTMLInputElement>(null);
  const inputRefs = [
    useRef<HTMLInputElement>(null),
    useRef<HTMLInputElement>(null),
    useRef<HTMLInputElement>(null),
    useRef<HTMLInputElement>(null),
  ];

  useEffect(() => {
    if (!open) {
      setSlots(EMPTY_SLOTS);
      setBusy(false);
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

  const activeFiles = slots.filter((f): f is File => f !== null);

  const assignFiles = (
    incoming: FileList | File[],
    targetSlotIdx: number | null,
  ) => {
    const picked = Array.from(incoming);
    if (!picked.length || busy) return;

    const valid: File[] = [];
    for (const f of picked) {
      if (!isSupportedOrderFile(f)) {
        setErrorMsg(
          `Formato non supportato per "${f.name}". Usa file .xls, .xlsx o .csv.`,
        );
        return;
      }
      valid.push(f);
    }

    if (valid.length > MAX_FILES) {
      setErrorMsg(
        `Selezionati ${valid.length} file: puoi caricare al massimo ${MAX_FILES} file (primi ${MAX_FILES} inseriti).`,
      );
    } else {
      setErrorMsg(null);
    }

    const toPlace = valid.slice(0, MAX_FILES);

    setSlots((prev) => {
      const next: OrderSlotTuple = [...prev] as OrderSlotTuple;

      // Drop/select on a specific slot with 1 file replaces that slot directly
      if (targetSlotIdx !== null && toPlace.length === 1) {
        next[targetSlotIdx] = toPlace[0];
        return next;
      }

      // Drop on general dropzone / modal: fill empty slots first, then overwrite from slot 0
      if (targetSlotIdx === null) {
        let replaceCursor = 0;
        for (const file of toPlace) {
          const emptyIdx = next.findIndex((s) => s === null);
          if (emptyIdx >= 0) {
            next[emptyIdx] = file;
          } else {
            next[replaceCursor % MAX_FILES] = file;
            replaceCursor++;
          }
        }
        return next;
      }

      // Multiple files dropped onto a specific slot: place at targetSlotIdx first,
      // then fill empty slots, wrapping sequentially if all 4 slots are occupied.
      const usedSlots = new Set<number>();
      let wrapCursor = targetSlotIdx;
      for (let i = 0; i < toPlace.length; i++) {
        const file = toPlace[i];
        if (i === 0) {
          next[targetSlotIdx] = file;
          usedSlots.add(targetSlotIdx);
          continue;
        }
        const emptyAfter = next.findIndex((s, idx) => s === null && idx > targetSlotIdx && !usedSlots.has(idx));
        const emptyAny =
          emptyAfter >= 0
            ? emptyAfter
            : next.findIndex((s, idx) => s === null && !usedSlots.has(idx));
        if (emptyAny >= 0) {
          next[emptyAny] = file;
          usedSlots.add(emptyAny);
        } else {
          wrapCursor = (wrapCursor + 1) % MAX_FILES;
          next[wrapCursor] = file;
          usedSlots.add(wrapCursor);
        }
      }
      return next;
    });
  };

  const clearSlot = (slotIdx: number) => {
    setErrorMsg(null);
    setSlots((prev) => {
      const next: OrderSlotTuple = [...prev] as OrderSlotTuple;
      next[slotIdx] = null;
      return next;
    });
  };

  const resetDragStates = () => {
    modalDragDepthRef.current = 0;
    setModalDragActive(false);
    setDragSlot(null);
  };

  const handleSubmit = async () => {
    if (!activeFiles.length || busy) return;
    setBusy(true);
    setErrorMsg(null);
    try {
      await onImportFiles(activeFiles);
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

  return (
    <Dialog open={open} onOpenChange={(next) => !busy && onOpenChange(next)}>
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
            assignFiles(files, null);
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
          Carica <span className="font-medium text-foreground">1 file</span> (e
          opzionalmente fino a{' '}
          <span className="font-medium text-foreground">4 file</span> .xls,
          .xlsx o .csv) nel formato Order JOOR. Trascina i file direttamente qui
          sopra o selezionali nei singoli slot per unirli in un unico database.
        </p>

        {/* Dedicated multi-file drag-and-drop zone across the screen */}
        <input
          ref={dropZoneInputRef}
          type="file"
          accept={ACCEPTED_EXTENSIONS}
          multiple
          hidden
          onChange={(e) => {
            if (e.target.files?.length) {
              assignFiles(e.target.files, null);
            }
            e.target.value = '';
          }}
        />
        <button
          type="button"
          disabled={busy}
          onClick={() => dropZoneInputRef.current?.click()}
          className={cn(
            'flex w-full cursor-pointer flex-col items-center justify-center gap-1.5 rounded-md border-2 border-dashed px-4 py-4 text-center transition-colors disabled:cursor-not-allowed',
            modalDragActive && dragSlot === null
              ? 'border-gold bg-gold/10 text-foreground'
              : 'border-border bg-card/50 text-muted-foreground hover:border-gold/70 hover:bg-card',
          )}
        >
          <Upload
            className={cn(
              'h-5 w-5 transition-transform',
              modalDragActive && dragSlot === null
                ? 'scale-110 text-gold'
                : 'text-gold/80',
            )}
          />
          <span className="text-xs font-medium uppercase tracking-[0.14em] text-foreground">
            {modalDragActive && dragSlot === null
              ? 'Rilascia qui i file da importare'
              : 'Trascina e rilascia qui da 1 a 4 file'}
          </span>
          <span className="text-xs text-muted-foreground">
            oppure clicca per selezionare più file .xls / .xlsx / .csv insieme
          </span>
        </button>

        <div className="space-y-2.5">
          {[0, 1, 2, 3].map((idx) => {
            const file = slots[idx];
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
                      assignFiles(e.target.files, idx);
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
                      assignFiles(files, idx);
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
                    disabled={busy}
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
                        <p className="truncate text-sm font-medium text-foreground">
                          {file.name}{' '}
                          <span className="ml-1 text-xs font-normal text-muted-foreground">
                            ({formatFileSize(file.size)})
                          </span>
                        </p>
                      ) : (
                        <p className="truncate text-sm text-muted-foreground">
                          Clicca o trascina qui un file .xls / .xlsx / .csv
                        </p>
                      )}
                    </div>
                  </button>

                  {file ? (
                    <button
                      type="button"
                      disabled={busy}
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
                      disabled={busy}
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

        {errorMsg && (
          <div className="rounded-md border border-destructive/40 bg-destructive/10 px-3 py-2 text-xs text-destructive">
            {errorMsg}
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
              disabled={busy}
              onClick={() => onOpenChange(false)}
            >
              Annulla
            </Button>
            <Button
              type="button"
              disabled={activeFiles.length === 0 || busy}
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
