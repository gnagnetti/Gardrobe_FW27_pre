import React, {forwardRef, useEffect, useState} from 'react';
import * as DialogPrimitive from '@radix-ui/react-dialog';
import * as DropdownPrimitive from '@radix-ui/react-dropdown-menu';
import * as CheckboxPrimitive from '@radix-ui/react-checkbox';
import {Check, Maximize2, Minimize2, X} from 'lucide-react';
import {getDisplayImageUrl} from '../../lib/exporters';

export function cn(...parts: Array<string | false | null | undefined>): string {
  return parts.filter(Boolean).join(' ');
}

interface ButtonProps extends React.ButtonHTMLAttributes<HTMLButtonElement> {
  variant?: 'default' | 'outline' | 'secondary';
  size?: 'default' | 'sm';
}

export const Button = forwardRef<HTMLButtonElement, ButtonProps>(
  ({className, variant = 'default', size = 'default', ...props}, ref) => {
    const base =
      'inline-flex items-center justify-center gap-2 whitespace-nowrap rounded-md text-sm font-medium cursor-pointer transition-colors focus-visible:outline-none focus-visible:ring-1 focus-visible:ring-ring disabled:pointer-events-none disabled:opacity-50 disabled:cursor-not-allowed [&_svg]:pointer-events-none [&_svg]:size-4 [&_svg]:shrink-0';
    const variants: Record<NonNullable<ButtonProps['variant']>, string> = {
      default: 'bg-primary text-primary-foreground shadow hover:bg-primary/90',
      outline:
        'border border-input bg-background shadow-sm hover:bg-accent hover:text-accent-foreground',
      secondary:
        'bg-secondary text-secondary-foreground shadow-sm hover:bg-secondary/80',
    };
    const sizes: Record<NonNullable<ButtonProps['size']>, string> = {
      default: 'h-9 px-4 py-2',
      sm: 'h-8 rounded-md px-3 text-xs',
    };
    return (
      <button
        ref={ref}
        className={cn(base, variants[variant], sizes[size], className)}
        {...props}
      />
    );
  },
);
Button.displayName = 'Button';

export const Dialog = DialogPrimitive.Root;
export const DialogTrigger = DialogPrimitive.Trigger;

interface DialogContentProps
  extends React.ComponentPropsWithoutRef<typeof DialogPrimitive.Content> {
  expandable?: boolean;
}

export const DialogContent = forwardRef<
  React.ComponentRef<typeof DialogPrimitive.Content>,
  DialogContentProps
>(({className, children, expandable = false, style, ...props}, ref) => {
  const [expanded, setExpanded] = useState(false);
  const [customSize, setCustomSize] = useState<{
    width: number;
    height: number;
  } | null>(null);
  const localRef = React.useRef<HTMLDivElement | null>(null);

  const setRefs = (node: HTMLDivElement | null) => {
    localRef.current = node;
    if (typeof ref === 'function') {
      ref(node);
    } else if (ref) {
      ref.current = node;
    }
  };

  const handleResizePointerDown = (
    e: React.PointerEvent<HTMLDivElement>,
  ) => {
    if (!expandable) return;
    e.preventDefault();
    e.stopPropagation();
    const el = localRef.current;
    if (!el) return;
    const rect = el.getBoundingClientRect();
    const startX = e.clientX;
    const startY = e.clientY;
    const startW = rect.width;
    const startH = rect.height;

    const onMove = (ev: PointerEvent) => {
      const maxW = Math.max(320, window.innerWidth - 16);
      const maxH = Math.max(240, window.innerHeight - 16);
      const minW = Math.min(520, maxW);
      const minH = Math.min(320, maxH);
      const nextW = Math.min(
        maxW,
        Math.max(minW, Math.round(startW + (ev.clientX - startX) * 2)),
      );
      const nextH = Math.min(
        maxH,
        Math.max(minH, Math.round(startH + (ev.clientY - startY) * 2)),
      );
      setExpanded(false);
      setCustomSize({width: nextW, height: nextH});
    };

    const onUp = () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
    };

    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
  };

  const hasCustomMaxWidth = /\bmax-w-/.test(className ?? '');
  const hasCustomDisplay = /\b(flex|inline-flex|block)\b/.test(className ?? '');

  const computedStyle: React.CSSProperties | undefined = expandable
    ? expanded
      ? {
          width: '97vw',
          height: '94vh',
          maxWidth: '97vw',
          maxHeight: '94vh',
          ...style,
        }
      : customSize
        ? {
            width: `${customSize.width}px`,
            height: `${customSize.height}px`,
            maxWidth: '98vw',
            maxHeight: '96vh',
            ...style,
          }
        : {
            width: 'min(92vw, calc(86vh * 16 / 9), 1360px)',
            height: 'min(86vh, calc(92vw * 9 / 16), 765px)',
            maxWidth: '96vw',
            maxHeight: '92vh',
            ...style,
          }
    : style;

  return (
    <DialogPrimitive.Portal>
      <DialogPrimitive.Overlay className="fixed inset-0 z-50 bg-black/50 backdrop-blur-[1px]" />
      <DialogPrimitive.Content
        ref={setRefs}
        style={computedStyle}
        className={cn(
          'fixed left-1/2 top-1/2 z-50 w-full -translate-x-1/2 -translate-y-1/2 gap-4 border border-border bg-background p-6 shadow-lg duration-200 rounded-md',
          !hasCustomDisplay && 'grid',
          !expandable && !hasCustomMaxWidth && 'max-w-lg',
          expandable && 'max-w-none',
          className,
        )}
        {...props}
      >
        {children}
        {expandable && (
          <>
            <button
              type="button"
              onClick={() => {
                setCustomSize(null);
                setExpanded((prev) => !prev);
              }}
              title={
                expanded || customSize
                  ? 'Ripristina vista 16:9'
                  : 'Espandi finestra'
              }
              aria-label={
                expanded || customSize
                  ? 'Ripristina vista 16:9'
                  : 'Espandi finestra'
              }
              className="absolute right-12 top-3.5 inline-flex h-7 w-7 items-center justify-center rounded-sm opacity-70 ring-offset-background cursor-pointer transition-opacity hover:opacity-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring focus-visible:ring-offset-2"
            >
              {expanded ? (
                <Minimize2 className="h-4 w-4" />
              ) : (
                <Maximize2 className="h-4 w-4" />
              )}
            </button>
            <div
              role="separator"
              aria-label="Ridimensiona finestra"
              title="Trascina per allargare (doppio clic per 16:9)"
              onPointerDown={handleResizePointerDown}
              onDoubleClick={() => {
                setExpanded(false);
                setCustomSize(null);
              }}
              className="absolute bottom-1 right-1 z-10 flex h-5 w-5 cursor-nwse-resize items-end justify-end p-0.5 text-muted-foreground/70 hover:text-gold"
            >
              <svg
                width="12"
                height="12"
                viewBox="0 0 12 12"
                fill="none"
                aria-hidden="true"
              >
                <path
                  d="M11 5L5 11M11 9L9 11"
                  stroke="currentColor"
                  strokeWidth="1.5"
                  strokeLinecap="round"
                />
              </svg>
            </div>
          </>
        )}
        <DialogPrimitive.Close className="absolute right-4 top-3.5 inline-flex h-7 w-7 items-center justify-center rounded-sm opacity-70 ring-offset-background cursor-pointer transition-opacity hover:opacity-100 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring focus-visible:ring-offset-2">
          <X className="h-4 w-4" />
          <span className="sr-only">Close</span>
        </DialogPrimitive.Close>
      </DialogPrimitive.Content>
    </DialogPrimitive.Portal>
  );
});
DialogContent.displayName = DialogPrimitive.Content.displayName;

export const DialogHeader = ({
  className,
  ...props
}: React.HTMLAttributes<HTMLDivElement>) => (
  <div
    className={cn('flex flex-col space-y-1.5 text-center sm:text-left', className)}
    {...props}
  />
);

export const DialogTitle = forwardRef<
  React.ComponentRef<typeof DialogPrimitive.Title>,
  React.ComponentPropsWithoutRef<typeof DialogPrimitive.Title>
>(({className, ...props}, ref) => (
  <DialogPrimitive.Title
    ref={ref}
    className={cn('text-lg font-semibold leading-none tracking-tight', className)}
    {...props}
  />
));
DialogTitle.displayName = DialogPrimitive.Title.displayName;

export const DropdownMenu = DropdownPrimitive.Root;
export const DropdownMenuTrigger = DropdownPrimitive.Trigger;

export const DropdownMenuContent = forwardRef<
  React.ComponentRef<typeof DropdownPrimitive.Content>,
  React.ComponentPropsWithoutRef<typeof DropdownPrimitive.Content>
>(({className, sideOffset = 4, ...props}, ref) => (
  <DropdownPrimitive.Portal>
    <DropdownPrimitive.Content
      ref={ref}
      sideOffset={sideOffset}
      className={cn(
        'z-50 min-w-[12rem] overflow-hidden rounded-md border border-border bg-popover p-1 text-popover-foreground shadow-md',
        className,
      )}
      {...props}
    />
  </DropdownPrimitive.Portal>
));
DropdownMenuContent.displayName = DropdownPrimitive.Content.displayName;

export const DropdownMenuItem = forwardRef<
  React.ComponentRef<typeof DropdownPrimitive.Item>,
  React.ComponentPropsWithoutRef<typeof DropdownPrimitive.Item>
>(({className, ...props}, ref) => (
  <DropdownPrimitive.Item
    ref={ref}
    className={cn(
      'relative flex cursor-pointer select-none items-center rounded-sm px-2 py-1.5 text-sm outline-none transition-colors focus:bg-accent focus:text-accent-foreground data-[disabled]:pointer-events-none data-[disabled]:opacity-50',
      className,
    )}
    {...props}
  />
));
DropdownMenuItem.displayName = DropdownPrimitive.Item.displayName;

export const DropdownMenuLabel = forwardRef<
  React.ComponentRef<typeof DropdownPrimitive.Label>,
  React.ComponentPropsWithoutRef<typeof DropdownPrimitive.Label>
>(({className, ...props}, ref) => (
  <DropdownPrimitive.Label
    ref={ref}
    className={cn(
      'px-2 py-1.5 text-xs font-semibold uppercase tracking-widest text-muted-foreground',
      className,
    )}
    {...props}
  />
));
DropdownMenuLabel.displayName = DropdownPrimitive.Label.displayName;

export const DropdownMenuSeparator = forwardRef<
  React.ComponentRef<typeof DropdownPrimitive.Separator>,
  React.ComponentPropsWithoutRef<typeof DropdownPrimitive.Separator>
>(({className, ...props}, ref) => (
  <DropdownPrimitive.Separator
    ref={ref}
    className={cn('-mx-1 my-1 h-px bg-border', className)}
    {...props}
  />
));
DropdownMenuSeparator.displayName = DropdownPrimitive.Separator.displayName;

export const Checkbox = forwardRef<
  React.ComponentRef<typeof CheckboxPrimitive.Root>,
  React.ComponentPropsWithoutRef<typeof CheckboxPrimitive.Root>
>(({className, ...props}, ref) => (
  <CheckboxPrimitive.Root
    ref={ref}
    className={cn(
      'grid place-content-center peer h-4 w-4 shrink-0 rounded-sm border border-primary shadow cursor-pointer focus-visible:outline-none focus-visible:ring-1 focus-visible:ring-ring disabled:cursor-not-allowed disabled:opacity-50 data-[state=checked]:bg-primary data-[state=checked]:text-primary-foreground',
      className,
    )}
    {...props}
  >
    <CheckboxPrimitive.Indicator className="grid place-content-center text-current">
      <Check className="h-3.5 w-3.5" />
    </CheckboxPrimitive.Indicator>
  </CheckboxPrimitive.Root>
));
Checkbox.displayName = CheckboxPrimitive.Root.displayName;

export function RemoteImage({
  src,
  alt,
  className,
}: {
  src: string;
  alt: string;
  className?: string;
}) {
  const [stage, setStage] = useState<'direct' | 'proxy' | 'failed'>('direct');

  useEffect(() => {
    setStage('direct');
  }, [src]);

  const proxied = getDisplayImageUrl(src);
  const currentSrc = stage === 'proxy' ? proxied : src;

  if (!src || stage === 'failed') {
    return (
      <div
        className={cn(
          'flex items-center justify-center bg-secondary text-[0.6rem] tracking-widest text-muted-foreground',
          className,
        )}
      >
        NO IMAGE
      </div>
    );
  }

  return (
    <img
      src={currentSrc}
      alt={alt}
      decoding="async"
      referrerPolicy="no-referrer"
      onError={() => {
        if (stage === 'direct' && proxied && proxied !== src) {
          setStage('proxy');
        } else {
          setStage('failed');
        }
      }}
      className={cn('object-cover', className)}
    />
  );
}
