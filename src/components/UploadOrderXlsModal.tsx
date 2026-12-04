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
const MAX_FILES = 3;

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

export function UploadOrderXlsModal({
  open,
  onOpenChange,
  onImportFiles,
}: {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  onImportFiles: (files: File[]) => Promise<void>;
}) {
  const [slots, setSlots] = useState<[File | null, File | null, File | null]>([
    null,
    null,
    null,
  ]);
  const [busy, setBusy] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [dragSlot, setDragSlot] = useState<number | null>(null);
  const inputRefs = [
    useRef<HTMLInputElement>(null),
    useRef<HTMLInputElement>(null),
    useRef<HTMLInputElement>(null),
  ];

  useEffect(() => {
    if (!open) {
      setSlots([null, null, null]);
      setBusy(false);
      setErrorMsg(null);
      setDragSlot(null);
    }
  }, [open]);

  const activeFiles = slots.filter((f): f is File => f !== null);

  const assignFilesFromSlot = (slotIdx: number, incoming: FileList | File[]) => {
    const picked = Array.from(incoming);
    if (!picked.length) return;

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

    setErrorMsg(null);
    setSlots((prev) => {
      const next: [File | null, File | null, File | null] = [...prev] as [
        File | null,
        File | null,
        File | null,
      ];
      if (valid.length === 1) {
        next[slotIdx] = valid[0];
        return next;
      }
      let cursor = slotIdx;
      for (const file of valid.slice(0, MAX_FILES)) {
        while (cursor < MAX_FILES && next[cursor] !== null && cursor !== slotIdx) {
          cursor++;
        }
        if (cursor < MAX_FILES) {
          next[cursor] = file;
          cursor++;
        }
      }
      return next;
    });
  };

  const clearSlot = (slotIdx: number) => {
    setErrorMsg(null);
    setSlots((prev) => {
      const next: [File | null, File | null, File | null] = [...prev] as [
        File | null,
        File | null,
        File | null,
      ];
      next[slotIdx] = null;
      return next;
    });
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
      <DialogContent className="max-w-xl border-border bg-background p-6">
        <DialogHeader className="pr-8">
          <p className="eyebrow">JOOR Excel Order · Multi-File Merge</p>
          <DialogTitle className="font-display text-3xl">
            Upload Order xls
          </DialogTitle>
        </DialogHeader>

        <p className="text-sm text-muted-foreground">
          Carica <span className="font-medium text-foreground">1 file</span> (e
          opzionalmente fino a{' '}
          <span className="font-medium text-foreground">3 file</span> .xls,
          .xlsx o .csv) nel formato Order JOOR. Se selezioni più file, verranno
          uniti automaticamente in un unico database per l&apos;analisi.
        </p>

        <div className="space-y-3">
          {[0, 1, 2].map((idx) => {
            const file = slots[idx];
            const isPrimary = idx === 0;
            return (
              <div key={idx}>
                <input
                  ref={inputRefs[idx]}
                  type="file"
                  accept={ACCEPTED_EXTENSIONS}
                  multiple={idx === 0}
                  hidden
                  onChange={(e) => {
                    if (e.target.files?.length) {
                      assignFilesFromSlot(idx, e.target.files);
                    }
                    e.target.value = '';
                  }}
                />
                <div
                  onDragOver={(e) => {
                    e.preventDefault();
                    setDragSlot(idx);
                  }}
                  onDragLeave={() =>
                    setDragSlot((curr) => (curr === idx ? null : curr))
                  }
                  onDrop={(e) => {
                    e.preventDefault();
                    setDragSlot(null);
                    if (e.dataTransfer.files?.length) {
                      assignFilesFromSlot(idx, e.dataTransfer.files);
                    }
                  }}
                  className={cn(
                    'flex items-center justify-between gap-3 rounded-md border px-4 py-3 transition-colors',
                    file
                      ? 'border-gold/70 bg-card'
                      : 'border-dashed border-border bg-background/60 hover:border-gold/60',
                    dragSlot === idx && 'border-gold bg-accent/40',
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
