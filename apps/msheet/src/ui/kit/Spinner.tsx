/** Indeterminate progress ring in the current text color; it stands still under prefers-reduced-motion. */
export function Spinner() {
  return <span aria-hidden="true" data-testid="kit-spinner"
    className="inline-block size-3.5 shrink-0 animate-spin rounded-full border-2 border-current border-t-transparent motion-reduce:animate-none" />;
}
