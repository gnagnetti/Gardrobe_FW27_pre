import {toast} from 'sonner';
import {
  exportTableExcel,
  exportTablePdf,
  sanitizeFilenameSlug,
} from '../lib/exporters';
import type {ReportTableData} from '../types/garderobe';
import {
  Button,
  Dialog,
  DialogContent,
  DialogHeader,
  DialogTitle,
  RemoteImage,
} from './ui/Primitives';

export function RankingTableModal({
  table,
  subtitle,
  onOpenChange,
}: {
  table: ReportTableData | null;
  subtitle: string;
  onOpenChange: (open: boolean) => void;
}) {
  if (!table) return null;

  return (
    <Dialog open={!!table} onOpenChange={onOpenChange}>
      <DialogContent expandable className="flex flex-col gap-3 overflow-hidden">
        <DialogHeader className="shrink-0 pr-16">
          <p className="eyebrow">{subtitle}</p>
          <DialogTitle className="font-display text-3xl">
            {table.title}
          </DialogTitle>
        </DialogHeader>

        <div className="flex shrink-0 justify-end gap-2">
          <Button
            variant="outline"
            size="sm"
            onClick={() => {
              toast.info('Generating PDF…');
              exportTablePdf(
                {title: table.title, subtitle},
                table.columns,
                table.rows,
              ).catch((err) => {
                console.error(err);
                toast.error('Could not generate PDF.');
              });
            }}
          >
            PDF
          </Button>
          <Button
            size="sm"
            onClick={() => {
              toast.info('Generating Excel…');
              exportTableExcel(
                table.title.slice(0, 28),
                table.columns,
                table.rows,
                `${sanitizeFilenameSlug(table.title)}.xlsx`,
              ).catch((err) => {
                console.error(err);
                toast.error('Could not generate Excel.');
              });
            }}
          >
            Excel
          </Button>
        </div>

        <div className="min-h-0 flex-1 overflow-auto pr-2">
          <table className="w-full text-sm">
            <thead>
              <tr className="border-b border-gold">
                <th className="eyebrow w-14 py-2 text-left">Image</th>
                {table.columns.map((col, idx) => (
                  <th key={`${idx}-${col}`} className="eyebrow py-2 text-left">
                    {col}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {table.rows.map((row) =>
                row.variant === 'separator' ? (
                  <tr key={row.id}>
                    <td
                      colSpan={table.columns.length + 1}
                      className="eyebrow border-y-2 border-gold bg-secondary py-2 text-center text-gold"
                    >
                      {String(row.cells[0] ?? '')}
                    </td>
                  </tr>
                ) : (
                  <tr
                    key={row.id}
                    className={
                      row.variant === 'total'
                        ? 'border-t-2 border-gold bg-secondary font-semibold'
                        : 'border-b border-border'
                    }
                  >
                    <td className="py-2 pr-4">
                      {row.variant === 'total' ? null : (
                        <RemoteImage
                          src={row.image ?? ''}
                          alt={String(row.cells[0] ?? '')}
                          className="h-10 w-10 border border-border"
                        />
                      )}
                    </td>
                    {row.cells.map((cell, idx) => (
                      <td key={idx} className="py-2 pr-4 tabular-nums">
                        {typeof cell === 'number'
                          ? cell.toLocaleString('it-IT')
                          : cell}
                      </td>
                    ))}
                  </tr>
                ),
              )}
            </tbody>
          </table>
        </div>
      </DialogContent>
    </Dialog>
  );
}
