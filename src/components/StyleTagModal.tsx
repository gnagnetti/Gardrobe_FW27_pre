import {useEffect, useMemo, useState} from 'react';
import {toast} from 'sonner';
import {extractUniqueStyleTags, rankStylesByTags} from '../lib/analysis';
import {exportTableExcel, exportTablePdf} from '../lib/exporters';
import type {OrderRow, RefRow, ReportTableRow} from '../types/garderobe';
import {
  Button,
  Checkbox,
  Dialog,
  DialogContent,
  DialogHeader,
  DialogTitle,
  RemoteImage,
} from './ui/Primitives';

const EXPORT_COLUMNS = ['#', 'Model', 'Color', 'StyleTag', 'Sold (pcs)'];

export function StyleTagModal({
  open,
  onOpenChange,
  orders,
  refRows,
  subtitle,
}: {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  orders: OrderRow[];
  refRows: RefRow[];
  subtitle: string;
}) {
  const availableTags = useMemo(
    () => extractUniqueStyleTags(orders, refRows),
    [orders, refRows],
  );
  const [selectedTags, setSelectedTags] = useState<string[]>([]);
  const [showResults, setShowResults] = useState(false);

  useEffect(() => {
    if (!open) setShowResults(false);
  }, [open]);

  const activeTags = useMemo(
    () => selectedTags.filter((t) => availableTags.includes(t)),
    [selectedTags, availableTags],
  );

  const ranked = useMemo(
    () => (showResults ? rankStylesByTags(orders, refRows, activeTags) : []),
    [showResults, orders, refRows, activeTags],
  );

  const best = useMemo(() => ranked.slice(0, 30), [ranked]);
  const worst = useMemo(() => {
    const worstCount = Math.max(0, Math.min(5, ranked.length - best.length));
    return worstCount > 0 ? ranked.slice(-worstCount) : [];
  }, [ranked, best.length]);

  const allSelected =
    availableTags.length > 0 && activeTags.length === availableTags.length;

  const exportRows: ReportTableRow[] = useMemo(
    () => [
      ...best.map((item, idx) => ({
        id: `tag-best-${item.key}-${idx}`,
        image: item.photo,
        cells: [
          `Best ${idx + 1}`,
          item.model,
          item.color,
          item.tags.join(', '),
          item.units,
        ],
      })),
      ...(worst.length
        ? [
            {
              id: 'tag-worst-sep',
              image: '',
              variant: 'separator' as const,
              cells: [`Bottom ${worst.length} — lowest performers`],
            },
            ...worst.map((item, idx) => ({
              id: `tag-worst-${item.key}-${idx}`,
              image: item.photo,
              cells: [
                `Worst ${worst.length - idx} (#${ranked.length - worst.length + idx + 1})`,
                item.model,
                item.color,
                item.tags.join(', '),
                item.units,
              ],
            })),
          ]
        : []),
    ],
    [best, worst, ranked.length],
  );

  const handleCloseResults = () => {
    setShowResults(false);
    onOpenChange(false);
  };

  return (
    <>
      <Dialog open={open && !showResults} onOpenChange={onOpenChange}>
        <DialogContent className="max-h-[80vh] overflow-y-auto sm:max-w-md">
          <DialogHeader>
            <p className="eyebrow">{subtitle}</p>
            <DialogTitle className="font-display text-3xl">
              Select StyleTags
            </DialogTitle>
          </DialogHeader>

          {availableTags.length === 0 ? (
            <p className="py-6 text-sm text-muted-foreground">
              No StyleTag values found in the current dataset.
            </p>
          ) : (
            <>
              <label className="flex cursor-pointer items-center gap-3 border-b border-border pb-3">
                <Checkbox
                  checked={allSelected}
                  onCheckedChange={(checked) =>
                    setSelectedTags(checked ? [...availableTags] : [])
                  }
                />
                <span className="eyebrow">
                  {allSelected ? 'Deselect all' : 'Select all'}
                </span>
              </label>

              <div className="space-y-2">
                {availableTags.map((tag) => (
                  <label
                    key={tag}
                    className="flex cursor-pointer items-center gap-3 text-sm"
                  >
                    <Checkbox
                      checked={activeTags.includes(tag)}
                      onCheckedChange={(checked) =>
                        setSelectedTags((prev) =>
                          checked
                            ? [...prev.filter((item) => availableTags.includes(item)), tag]
                            : prev.filter((item) => item !== tag),
                        )
                      }
                    />
                    <span>{tag}</span>
                  </label>
                ))}
              </div>
            </>
          )}

          <Button
            className="mt-4 w-full"
            disabled={activeTags.length === 0}
            onClick={() => setShowResults(true)}
          >
            Generate StyleTag Report
          </Button>
        </DialogContent>
      </Dialog>

      <Dialog
        open={open && showResults}
        onOpenChange={(nextOpen) => (!nextOpen ? handleCloseResults() : null)}
      >
        <DialogContent expandable className="flex flex-col gap-3 overflow-hidden">
          <DialogHeader className="shrink-0 pr-16">
            <p className="eyebrow">
              {subtitle} · {activeTags.join(', ')} · Best {best.length} / Worst{' '}
              {worst.length}
            </p>
            <DialogTitle className="font-display text-3xl">
              Best and Worst Style by StyleTag
            </DialogTitle>
          </DialogHeader>

          <div className="flex shrink-0 flex-wrap justify-end gap-2">
            <Button
              variant="outline"
              size="sm"
              onClick={() => setShowResults(false)}
            >
              Change tags
            </Button>
            <Button
              variant="outline"
              size="sm"
              onClick={() => {
                toast.info('Generating PDF…');
                exportTablePdf(
                  {title: 'Best and Worst Style by StyleTag', subtitle},
                  EXPORT_COLUMNS,
                  exportRows,
                ).catch((err) => {
                  console.error(err);
                  toast.error('Could not generate PDF.');
                });
              }}
            >
              Export PDF
            </Button>
            <Button
              size="sm"
              onClick={() => {
                toast.info('Generating Excel…');
                exportTableExcel(
                  'Best Worst StyleTag',
                  EXPORT_COLUMNS,
                  exportRows,
                  'best-worst-style-by-styletag.xlsx',
                ).catch((err) => {
                  console.error(err);
                  toast.error('Could not generate Excel.');
                });
              }}
            >
              Export XLS
            </Button>
          </div>

          <div className="min-h-0 flex-1 space-y-6 overflow-y-auto pr-2">
            {ranked.length === 0 ? (
              <p className="text-sm text-muted-foreground">
                No models matched the selected StyleTags.
              </p>
            ) : (
              <>
                <div>
                  <p className="eyebrow mb-3 text-gold">
                    Best {best.length} Performers (Top 30)
                  </p>
                  <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4">
                    {best.map((item, idx) => (
                      <article
                        key={item.key}
                        className="flex min-w-0 gap-3 border border-border bg-card p-3"
                      >
                        <RemoteImage
                          src={item.photo}
                          alt={item.model}
                          className="h-24 w-20 shrink-0 border border-border"
                        />
                        <div className="min-w-0">
                          <p className="eyebrow text-gold tabular-nums">
                            Best #{idx + 1}
                          </p>
                          <p className="truncate font-display text-lg">
                            {item.model}
                          </p>
                          <p className="truncate text-xs text-muted-foreground">
                            {item.category} · {item.color}
                          </p>
                          <p className="mt-1 truncate text-xs text-muted-foreground">
                            {item.tags.join(', ')}
                          </p>
                          <p className="mt-2 font-display text-xl text-gold tabular-nums">
                            Sold: {item.units.toLocaleString('it-IT')} pcs
                          </p>
                        </div>
                      </article>
                    ))}
                  </div>
                </div>

                {worst.length > 0 && (
                  <div className="border-t border-border pt-5">
                    <p className="eyebrow mb-3 text-destructive">
                      Worst {worst.length} — Lowest Performers
                    </p>
                    <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4">
                      {worst.map((item, idx) => {
                        const trueRank = ranked.length - worst.length + idx + 1;
                        return (
                          <article
                            key={`worst-${item.key}`}
                            className="flex min-w-0 gap-3 border border-destructive/30 bg-card p-3"
                          >
                            <RemoteImage
                              src={item.photo}
                              alt={item.model}
                              className="h-24 w-20 shrink-0 border border-border"
                            />
                            <div className="min-w-0">
                              <p className="eyebrow text-destructive tabular-nums">
                                Worst {worst.length - idx} · #{trueRank}
                              </p>
                              <p className="truncate font-display text-lg">
                                {item.model}
                              </p>
                              <p className="truncate text-xs text-muted-foreground">
                                {item.category} · {item.color}
                              </p>
                              <p className="mt-1 truncate text-xs text-muted-foreground">
                                {item.tags.join(', ')}
                              </p>
                              <p className="mt-2 font-display text-xl text-destructive tabular-nums">
                                Sold: {item.units.toLocaleString('it-IT')} pcs
                              </p>
                            </div>
                          </article>
                        );
                      })}
                    </div>
                  </div>
                )}
              </>
            )}
          </div>
        </DialogContent>
      </Dialog>
    </>
  );
}
