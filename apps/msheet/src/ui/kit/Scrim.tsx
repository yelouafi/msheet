/** Dimming layer over a locked (inert) surface. It takes the pointer with a progress cursor and is hidden from assistive technology. */
export function Scrim({testId}: {testId?: string}) {
  return <div aria-hidden="true" data-testid={testId} className="fixed inset-0 z-(--layer-finder) cursor-progress bg-backdrop print:hidden" />;
}
