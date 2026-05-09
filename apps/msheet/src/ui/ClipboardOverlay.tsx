import { getBoundsLayoutRect, type GridLayoutMetrics } from "./spreadsheet-ui-layout";
import { rectToStyle } from "./layout/sheet-layout";
import type { GridViewportState } from "./layout/grid-viewport-state";
import {
  getPaneAdjustedRect,
  type FreezePaneMetrics,
} from "./freeze-pane-layout";
import { useClipboardOverlayStoreBridge } from "./use-clipboard-overlay-store-bridge";

interface ClipboardOverlayProps {
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  viewport: GridViewportState;
}

export function ClipboardOverlay({ freeze, layout, viewport }: ClipboardOverlayProps) {
  const {
    activeSheetId,
    clipboard,
    clipboardMode,
    showClipboardOverlay,
  } = useClipboardOverlayStoreBridge();

  if (!clipboard || !clipboardMode || !showClipboardOverlay) return null;
  if (clipboard.sourceSheetId !== activeSheetId) return null;

  const rect = getBoundsLayoutRect(layout, clipboard.bounds);
  if (!rect) return null;
  const adjustedRect = getPaneAdjustedRect(rect, viewport, freeze);

  const primary = clipboardMode === "cut" ? "#d97706" : "#111827";
  const secondary = "#ffffff";
  const fill = clipboardMode === "cut" ? "rgba(245, 158, 11, 0.12)" : "rgba(26, 115, 232, 0.04)";
  const label = clipboardMode === "cut" ? "CUT" : "COPY";

  return (
    <div
      className="absolute pointer-events-none z-[7]"
      style={rectToStyle(adjustedRect)}
    >
      <div
        className="msheet-clipboard-ants absolute inset-0"
        style={{
          backgroundColor: fill,
          backgroundImage: [
            `repeating-linear-gradient(90deg, ${primary} 0 8px, ${secondary} 8px 14px)`,
            `repeating-linear-gradient(180deg, ${primary} 0 8px, ${secondary} 8px 14px)`,
            `repeating-linear-gradient(90deg, ${primary} 0 8px, ${secondary} 8px 14px)`,
            `repeating-linear-gradient(180deg, ${primary} 0 8px, ${secondary} 8px 14px)`,
          ].join(", "),
          backgroundSize: "100% 2px, 2px 100%, 100% 2px, 2px 100%",
          backgroundPosition: "0 0, 100% 0, 0 100%, 0 0",
          backgroundRepeat: "no-repeat",
          boxShadow:
            clipboardMode === "cut"
              ? "inset 0 0 0 1px rgba(217, 119, 6, 0.45)"
              : "inset 0 0 0 1px rgba(17, 24, 39, 0.2)",
        }}
      />
      <div
        className="absolute -top-5 left-0 rounded-sm px-1.5 py-0.5 text-[10px] font-semibold tracking-[0.16em] text-white shadow-sm"
        style={{
          backgroundColor: clipboardMode === "cut" ? "#d97706" : "#111827",
        }}
      >
        {label}
      </div>
    </div>
  );
}
