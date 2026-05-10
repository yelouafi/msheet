import {
  coverGridSeamStrokeRect,
  rectToStyle,
  snapThinStrokeRect,
} from "./layout/sheet-layout";
import {
  getCoveredOutlineSideStyle,
  OUTLINE_SIDE_ENTRIES,
  type OutlineAxis,
  type FillHandleOutlineFrame,
} from "./fill-handle-overlay-model";
import type { LayoutRect } from "./spreadsheet-ui-layout";
import { GridStickyPane, getStickyPanePosition } from "./GridStickyPane";

const SELECTION_OUTLINE_CLASS_NAME = "absolute bg-blue-600";

export interface SelectionOutlineFrame extends FillHandleOutlineFrame {
  clipBounds?: LayoutRect | null;
  stickyLeftOffset?: number;
  stickyTopOffset?: number;
  stickyX?: boolean;
  stickyY?: boolean;
}

interface SelectionOutlineOverlayProps {
  clipBounds?: LayoutRect | null;
  frames: SelectionOutlineFrame[];
}

export function SelectionOutlineOverlay({ clipBounds, frames }: SelectionOutlineOverlayProps) {
  return (
    <>
      {frames.map((frame, index) => (
        <SelectionOutlineFrameElement
          key={`${frame.rect.left}:${frame.rect.top}:${frame.rect.width}:${frame.rect.height}:${index}`}
          clipBounds={clipBounds}
          frame={frame}
          index={index}
          isPrimary={index === frames.length - 1}
        />
      ))}
    </>
  );
}

function SelectionOutlineFrameElement({
  clipBounds,
  frame,
  index,
  isPrimary,
}: {
  clipBounds?: LayoutRect | null;
  frame: SelectionOutlineFrame;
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
  const framePosition = getStickyPanePosition({
    left: frame.rect.left,
    placement,
    top: frame.rect.top,
  });
  const positionedFrameRect = {
    ...frame.rect,
    ...framePosition,
  };
  const outline = (
    <div
      data-testid={isPrimary ? "selection-outline" : undefined}
      data-selection-range-index={index}
      className="absolute pointer-events-none z-[11] overflow-visible"
      style={{
        ...rectToStyle(positionedFrameRect),
        opacity: 0,
      }}
    >
      {OUTLINE_SIDE_ENTRIES.map(([side, axis]) => {
        const sideRect = frame.sides[side];
        if (!sideRect) return null;
        const style = getVisibleOutlineSideStyle(sideRect, frame.rect, axis, frame.clipBounds ?? clipBounds);
        if (!style) return null;

        return (
          <div
            key={side}
            data-selection-side={side}
            className={SELECTION_OUTLINE_CLASS_NAME}
            style={style}
          />
        );
      })}
    </div>
  );

  return (
    <GridStickyPane
      className="pointer-events-none"
      stickyX={stickyX}
      stickyY={stickyY}
      zIndex={11}
    >
      {outline}
    </GridStickyPane>
  );
}

function getVisibleOutlineSideStyle(
  sideRect: LayoutRect,
  frameRect: LayoutRect,
  axis: OutlineAxis,
  clipBounds: LayoutRect | null | undefined,
) {
  if (!clipBounds) return getCoveredOutlineSideStyle(sideRect, frameRect, axis);

  const snapped = snapThinStrokeRect(sideRect, axis);
  const covered = coverGridSeamStrokeRect(snapped, axis);
  const visibleRect = getClippedSideRect(covered, clipBounds);
  if (!visibleRect) return null;

  return rectToStyle({
    left: visibleRect.left - frameRect.left,
    top: visibleRect.top - frameRect.top,
    width: visibleRect.width,
    height: visibleRect.height,
  });
}

function getClippedSideRect(
  sideRect: LayoutRect | null,
  clipBounds: LayoutRect | null | undefined,
): LayoutRect | null {
  if (!sideRect || !clipBounds) return sideRect;

  const left = Math.max(sideRect.left, clipBounds.left);
  const top = Math.max(sideRect.top, clipBounds.top);
  const right = Math.min(sideRect.left + sideRect.width, clipBounds.left + clipBounds.width);
  const bottom = Math.min(sideRect.top + sideRect.height, clipBounds.top + clipBounds.height);

  if (right <= left || bottom <= top) return null;

  return {
    left,
    top,
    width: right - left,
    height: bottom - top,
  };
}
