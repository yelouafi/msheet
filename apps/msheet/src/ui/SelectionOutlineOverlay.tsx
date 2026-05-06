import { rectToStyle } from "./layout/sheet-layout";
import {
  getCoveredOutlineSideStyle,
  OUTLINE_SIDE_ENTRIES,
  type FillHandleOutlineFrame,
} from "./fill-handle-overlay-model";

const SELECTION_OUTLINE_CLASS_NAME = "absolute bg-blue-600";

interface SelectionOutlineOverlayProps {
  frames: FillHandleOutlineFrame[];
}

export function SelectionOutlineOverlay({ frames }: SelectionOutlineOverlayProps) {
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

            return (
              <div
                key={side}
                data-selection-side={side}
                className={SELECTION_OUTLINE_CLASS_NAME}
                style={getCoveredOutlineSideStyle(sideRect, frame.rect, axis)}
              />
            );
          })}
        </div>
      ))}
    </>
  );
}
