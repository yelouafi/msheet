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

const SELECTION_OUTLINE_CLASS_NAME = "absolute bg-blue-600";

export interface SelectionOutlineFrame extends FillHandleOutlineFrame {
  clipBounds?: LayoutRect | null;
}

interface SelectionOutlineOverlayProps {
  clipBounds?: LayoutRect | null;
  frames: SelectionOutlineFrame[];
}

export function SelectionOutlineOverlay({ clipBounds, frames }: SelectionOutlineOverlayProps) {
  return (
    <>
      {frames.map((frame, index) => (
        <div
          key={`${frame.rect.left}:${frame.rect.top}:${frame.rect.width}:${frame.rect.height}:${index}`}
          data-testid={index === frames.length - 1 ? "selection-outline" : undefined}
          data-selection-range-index={index}
          className="absolute pointer-events-none z-[11] overflow-visible"
          style={rectToStyle(frame.rect)}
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
      ))}
    </>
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
