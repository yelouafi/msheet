import type { MouseEvent as ReactMouseEvent } from "react";
import {
  createSelectionOverlayHitModel,
  type SelectionOverlayFrame,
} from "@msheet/renderer";
import type { GridLayoutMetrics, LayoutRect } from "./spreadsheet-ui-layout";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import { useFillHandleOverlayStoreBridge } from "./use-fill-handle-overlay-store-bridge";
import { GridStickyPane, getStickyPanePositionStyle } from "./GridStickyPane";

interface FillHandleOverlayProps {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  onHandleMouseDown: (event: ReactMouseEvent<HTMLDivElement>) => void;
}

export function FillHandleOverlay({
  layout,
  renderTransaction,
  onHandleMouseDown,
}: FillHandleOverlayProps) {
  const {
    editingCell,
    selection,
  } = useFillHandleOverlayStoreBridge();

  if (editingCell) return null;

  const {
    canAutofill,
    fillHandleRect,
    frames,
    primaryFrame,
  } = createSelectionOverlayHitModel({
    layout,
    renderTransaction,
    selection,
  });
  return (
    <>
      <SelectionHitRegionOverlay frames={frames} />
      {canAutofill && fillHandleRect && primaryFrame ? (
        <FillHandle
          frame={primaryFrame}
          rect={fillHandleRect}
          onHandleMouseDown={onHandleMouseDown}
        />
      ) : null}
    </>
  );
}

function SelectionHitRegionOverlay({
  frames,
}: {
  frames: SelectionOverlayFrame[];
}) {
  return (
    <>
      {frames.map((frame, index) => (
        <SelectionHitRegion
          key={`${frame.rect.left}:${frame.rect.top}:${frame.rect.width}:${frame.rect.height}:${index}`}
          frame={frame}
          index={index}
          isPrimary={index === frames.length - 1}
        />
      ))}
    </>
  );
}

function SelectionHitRegion({
  frame,
  index,
  isPrimary,
}: {
  frame: SelectionOverlayFrame;
  index: number;
  isPrimary: boolean;
}) {
  const stickyX = frame.stickyX === true;
  const stickyY = frame.stickyY === true;
  const placement = {
    stickyLeftOffset: frame.stickyLeftOffset,
    stickyTopOffset: frame.stickyTopOffset,
    stickyX,
    stickyY,
  };
  const region = (
    <div
      data-testid={isPrimary ? "selection-hit-region" : undefined}
      data-selection-range-index={index}
      className="absolute pointer-events-none z-[11]"
      style={{
        ...getStickyPanePositionStyle({
          left: frame.rect.left,
          placement,
          top: frame.rect.top,
        }),
        width: `${frame.rect.width}px`,
        height: `${frame.rect.height}px`,
        opacity: 0,
      }}
    />
  );

  return (
    <GridStickyPane
      className="pointer-events-none"
      stickyX={stickyX}
      stickyY={stickyY}
      zIndex={11}
    >
      {region}
    </GridStickyPane>
  );
}

function FillHandle({
  frame,
  rect,
  onHandleMouseDown,
}: {
  frame: SelectionOverlayFrame;
  rect: LayoutRect;
  onHandleMouseDown: (event: ReactMouseEvent<HTMLDivElement>) => void;
}) {
  const stickyX = frame.stickyX === true;
  const stickyY = frame.stickyY === true;
  const placement = {
    stickyLeftOffset: frame.stickyLeftOffset,
    stickyTopOffset: frame.stickyTopOffset,
    stickyX,
    stickyY,
  };
  const handle = (
    <div
      className="absolute z-[12] shadow-sm"
      data-testid="fill-handle"
      style={{
        ...getStickyPanePositionStyle({
          left: rect.left,
          placement,
          top: rect.top,
        }),
        width: `${rect.width}px`,
        height: `${rect.height}px`,
        backgroundColor: "#1a73e8",
        boxShadow: "0 0 0 1px #ffffff",
        cursor: "crosshair",
        opacity: 0,
      }}
      onPointerDownCapture={(event) => {
        event.stopPropagation();
      }}
      onMouseDown={onHandleMouseDown}
      title="Drag to fill"
    />
  );

  return (
    <GridStickyPane
      stickyX={stickyX}
      stickyY={stickyY}
      zIndex={12}
    >
      {handle}
    </GridStickyPane>
  );
}
