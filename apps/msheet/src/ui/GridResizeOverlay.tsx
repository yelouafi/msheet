import type { GridResizeOverlayViewModel } from "./spreadsheet-ui-renderer";

interface GridResizeOverlayProps {
  model: GridResizeOverlayViewModel | null;
}

export function GridResizeOverlay({
  model,
}: GridResizeOverlayProps) {
  if (!model) return null;
  const { badgePosition, cursor, guideRect } = model;

  return (
    <>
      <div
        data-testid="resize-overlay"
        aria-hidden="true"
        className="pointer-events-none fixed inset-0 z-40"
        style={{ cursor }}
      />
      <div
        data-testid="resize-ghost-line"
        aria-hidden="true"
        className="pointer-events-none fixed z-50 bg-blue-500 shadow-[0_0_0_1px_rgba(59,130,246,0.3)]"
        style={{
          height: `${guideRect.height}px`,
          left: `${guideRect.left}px`,
          top: `${guideRect.top}px`,
          transform: guideRect.transform,
          width: `${guideRect.width}px`,
        }}
      />
      <div
        data-testid="resize-size-badge"
        aria-hidden="true"
        className="pointer-events-none fixed z-50 rounded bg-blue-600 px-2 py-1 text-[11px] font-medium text-white shadow-sm"
        style={{
          left: `${badgePosition.left}px`,
          top: `${badgePosition.top}px`,
        }}
      >
        {model.label}
      </div>
    </>
  );
}
