import { rectToStyle } from "./layout/sheet-layout";
import {
  getDashedOutlineSideStyle,
  OUTLINE_SIDE_ENTRIES,
  type FillHandleOutlineFrame,
} from "./fill-handle-overlay-model";

interface AutofillPreviewOverlayProps {
  frame: FillHandleOutlineFrame | null;
}

export function AutofillPreviewOverlay({ frame }: AutofillPreviewOverlayProps) {
  if (!frame) return null;

  return (
    <>
      <div
        className="absolute pointer-events-none z-[7]"
        style={{
          ...rectToStyle(frame.rect),
          opacity: 0,
        }}
      >
        <div
          className="absolute inset-0"
          style={{
            backgroundColor: "rgba(26, 115, 232, 0.06)",
          }}
        />
      </div>
      <div
        className="absolute pointer-events-none z-[8] overflow-visible"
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
              className="absolute"
              style={getDashedOutlineSideStyle(sideRect, frame.rect, axis)}
            />
          );
        })}
      </div>
    </>
  );
}
