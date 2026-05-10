import { rectToStyle } from "./layout/sheet-layout";
import {
  getCoveredOutlineSideStyle,
  OUTLINE_SIDE_ENTRIES,
  type FillHandleOutlineFrame,
} from "./fill-handle-overlay-model";

const SPILL_OUTLINE_CLASS_NAME = "absolute bg-emerald-500";

interface SpillOutlineOverlayProps {
  frame: FillHandleOutlineFrame | null;
}

export function SpillOutlineOverlay({ frame }: SpillOutlineOverlayProps) {
  if (!frame) return null;

  return (
    <div
      data-testid="spill-outline"
      className="absolute pointer-events-none z-[10] overflow-visible"
      style={{
        ...rectToStyle(frame.rect),
        opacity: 0,
      }}
    >
      {OUTLINE_SIDE_ENTRIES.map(([side, axis]) => {
        const sideRect = frame.sides[side];
        if (!sideRect) return null;

        return (
          <div
            key={side}
            data-spill-side={side}
            className={SPILL_OUTLINE_CLASS_NAME}
            style={getCoveredOutlineSideStyle(sideRect, frame.rect, axis)}
          />
        );
      })}
    </div>
  );
}
