import type { RefObject } from "react";
import type { GridRuntimeResizePreview } from "./spreadsheet-ui-renderer";

interface GridResizeOverlayProps {
  gridRef: RefObject<HTMLDivElement | null>;
  resizePreview: GridRuntimeResizePreview | null;
}

export function GridResizeOverlay({
  gridRef,
  resizePreview,
}: GridResizeOverlayProps) {
  const gridRect = resizePreview ? gridRef.current?.getBoundingClientRect() ?? null : null;
  if (!resizePreview || !gridRect) return null;

  const resizeCursor = resizePreview.axis === "column" ? "col-resize" : "row-resize";
  const resizeGuideStyle = resizePreview.axis === "column"
    ? {
        left: `${resizePreview.currentClientPos}px`,
        top: `${gridRect.top}px`,
        height: `${gridRect.height}px`,
        width: "2px",
        transform: "translateX(-1px)",
      }
    : {
        top: `${resizePreview.currentClientPos}px`,
        left: `${gridRect.left}px`,
        width: `${gridRect.width}px`,
        height: "2px",
        transform: "translateY(-1px)",
      };
  const resizeBadgeStyle = resizePreview.axis === "column"
    ? {
        left: `${resizePreview.currentClientPos + 8}px`,
        top: `${gridRect.top + 8}px`,
      }
    : {
        left: `${gridRect.left + 8}px`,
        top: `${resizePreview.currentClientPos + 8}px`,
      };

  return (
    <>
      <div
        data-testid="resize-overlay"
        aria-hidden="true"
        className="pointer-events-none fixed inset-0 z-40"
        style={{ cursor: resizeCursor }}
      />
      <div
        data-testid="resize-ghost-line"
        aria-hidden="true"
        className="pointer-events-none fixed z-50 bg-blue-500 shadow-[0_0_0_1px_rgba(59,130,246,0.3)]"
        style={resizeGuideStyle}
      />
      <div
        data-testid="resize-size-badge"
        aria-hidden="true"
        className="pointer-events-none fixed z-50 rounded bg-blue-600 px-2 py-1 text-[11px] font-medium text-white shadow-sm"
        style={resizeBadgeStyle}
      >
        {resizePreview.size}px
      </div>
    </>
  );
}
