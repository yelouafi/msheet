/**
 * Full-window target shown while files are dragged over the page: a dashed frame inset around the whole window (drop
 * anywhere) and a centre card with a title and one hint line (the accepted types). It
 * lets every pointer and drag event through, so the elements under it keep receiving them, and it never takes focus.
 */
export function DropOverlay({title, hint, testId}: {title: string; hint: string; testId?: string}) {
  return <div data-testid={testId} className="pointer-events-none fixed inset-0 z-(--layer-finder) flex items-center justify-center bg-backdrop p-6 print:hidden">
    <div data-testid="drop-overlay-frame" aria-hidden="true" className="absolute inset-3 rounded-dialog border-2 border-dashed border-accent" />
    <div className="relative flex flex-col items-center gap-1 rounded-dialog border-2 border-dashed border-accent bg-surface px-10 py-8 shadow-dialog">
      <p className="text-title font-semibold text-fg">{title}</p>
      <p className="text-body text-fg-muted">{hint}</p>
    </div>
  </div>;
}
