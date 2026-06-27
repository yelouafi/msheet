import {
  CopyIcon,
  DeleteIcon,
} from "./icons";
import { useState } from "react";
import type {
  KeyboardEvent as ReactKeyboardEvent,
  PointerEvent as ReactPointerEvent,
} from "react";
import type {
  GridSheetObjectOverlayViewModel,
  GridSheetObjectViewModel,
} from "./spreadsheet-ui-renderer";

interface SheetObjectOverlayProps {
  model: GridSheetObjectOverlayViewModel;
}

interface SheetObjectDragState {
  anchor: GridSheetObjectViewModel["anchor"];
  id: string;
  mode: "move" | "resize";
  startX: number;
  startY: number;
}

interface SheetObjectDragPreview {
  deltaX: number;
  deltaY: number;
  mode: SheetObjectDragState["mode"];
}

const MIN_SHEET_OBJECT_SIZE = 24;

export function SheetObjectOverlay({ model }: SheetObjectOverlayProps) {
  if (model.objects.length === 0) return null;

  return (
    <>
      {model.objects.map((object) => (
        <SheetObject
          key={object.id}
          model={model}
          object={object}
        />
      ))}
    </>
  );
}

function SheetObject({
  model,
  object,
}: {
  model: GridSheetObjectOverlayViewModel;
  object: GridSheetObjectViewModel;
}) {
  const dispatch = model.commands.dispatchCommand;
  const select = () => dispatch(model.commands.createSelectCommand(object.id));
  const [dragPreview, setDragPreview] = useState<SheetObjectDragPreview | null>(null);

  const startDrag = (
    event: ReactPointerEvent<HTMLDivElement>,
    mode: SheetObjectDragState["mode"],
  ) => {
    event.preventDefault();
    event.stopPropagation();
    event.currentTarget.focus();
    select();

    const drag: SheetObjectDragState = {
      anchor: object.anchor,
      id: object.id,
      mode,
      startX: event.clientX,
      startY: event.clientY,
    };

    let cleanup = () => {};
    const handlePointerMove = (moveEvent: PointerEvent) => {
      moveEvent.preventDefault();
      setDragPreview({
        deltaX: moveEvent.clientX - drag.startX,
        deltaY: moveEvent.clientY - drag.startY,
        mode: drag.mode,
      });
    };
    const handlePointerUp = (upEvent: PointerEvent) => {
      const deltaX = upEvent.clientX - drag.startX;
      const deltaY = upEvent.clientY - drag.startY;
      const nextAnchor = drag.mode === "move"
        ? {
            ...drag.anchor,
            offsetX: drag.anchor.offsetX + deltaX,
            offsetY: drag.anchor.offsetY + deltaY,
          }
        : {
            ...drag.anchor,
            width: drag.anchor.width + deltaX,
            height: drag.anchor.height + deltaY,
          };

      dispatch(model.commands.createUpdateAnchorCommand(drag.id, nextAnchor));
      cleanup();
    };
    const handlePointerCancel = () => cleanup();
    cleanup = () => {
      setDragPreview(null);
      window.removeEventListener("pointermove", handlePointerMove);
      window.removeEventListener("pointerup", handlePointerUp);
      window.removeEventListener("pointercancel", handlePointerCancel);
    };

    window.addEventListener("pointermove", handlePointerMove);
    window.addEventListener("pointerup", handlePointerUp, { once: true });
    window.addEventListener("pointercancel", handlePointerCancel, { once: true });
  };

  const handleKeyDown = (event: ReactKeyboardEvent<HTMLDivElement>) => {
    if (!object.selected) return;
    if (event.key === "Backspace" || event.key === "Delete") {
      event.preventDefault();
      dispatch(model.commands.createDeleteCommand(object.id));
    }
  };
  const previewRect = resolvePreviewRect(object, dragPreview);

  return (
    <div
      role="button"
      tabIndex={0}
      aria-label={object.name}
      data-testid={`sheet-object-${object.id}`}
      className={`pointer-events-auto absolute overflow-hidden border bg-white shadow-sm outline-none ${
        object.selected
          ? "border-blue-500 ring-2 ring-blue-200"
          : "border-gray-300 hover:border-blue-300"
      }`}
      style={{
        left: previewRect.left,
        top: previewRect.top,
        width: previewRect.width,
        height: previewRect.height,
        zIndex: 20 + object.zIndex,
      }}
      onKeyDown={handleKeyDown}
      onPointerDown={(event) => startDrag(event, "move")}
    >
      <div className="flex h-full flex-col bg-white">
        <div className="flex h-8 items-center justify-between border-b border-gray-200 bg-gray-50 px-2 text-[12px] font-medium text-gray-700">
          <span className="truncate">{object.name}</span>
          {object.selected ? (
            <div className="flex items-center gap-1">
              <button
                type="button"
                className="flex h-6 w-6 items-center justify-center rounded hover:bg-gray-200"
                title="Duplicate"
                aria-label="Duplicate"
                onPointerDown={(event) => event.stopPropagation()}
                onClick={(event) => {
                  event.stopPropagation();
                  dispatch(model.commands.createDuplicateCommand(object.id));
                }}
              >
                <CopyIcon />
              </button>
              <button
                type="button"
                className="flex h-6 w-6 items-center justify-center rounded hover:bg-gray-200"
                title="Delete"
                aria-label="Delete"
                onPointerDown={(event) => event.stopPropagation()}
                onClick={(event) => {
                  event.stopPropagation();
                  dispatch(model.commands.createDeleteCommand(object.id));
                }}
              >
                <DeleteIcon />
              </button>
            </div>
          ) : null}
        </div>
        <div className="flex min-h-0 flex-1 items-center justify-center bg-gradient-to-br from-slate-50 to-white">
          <div className="flex h-[58%] w-[72%] items-end gap-3 border-b border-l border-gray-300 px-4 pb-3">
            <div className="h-[42%] flex-1 rounded-t bg-blue-400" />
            <div className="h-[70%] flex-1 rounded-t bg-emerald-400" />
            <div className="h-[52%] flex-1 rounded-t bg-amber-400" />
            <div className="h-[88%] flex-1 rounded-t bg-rose-400" />
          </div>
        </div>
      </div>
      {object.selected ? (
        <div
          data-testid={`sheet-object-resize-${object.id}`}
          className="absolute bottom-0 right-0 h-4 w-4 cursor-nwse-resize border-l border-t border-blue-500 bg-white"
          onPointerDown={(event) => startDrag(event, "resize")}
        />
      ) : null}
    </div>
  );
}

function resolvePreviewRect(
  object: GridSheetObjectViewModel,
  preview: SheetObjectDragPreview | null,
): GridSheetObjectViewModel["rect"] {
  if (!preview) return object.rect;
  if (preview.mode === "move") {
    return {
      ...object.rect,
      left: object.rect.left + preview.deltaX,
      top: object.rect.top + preview.deltaY,
    };
  }

  return {
    ...object.rect,
    width: Math.max(MIN_SHEET_OBJECT_SIZE, object.rect.width + preview.deltaX),
    height: Math.max(MIN_SHEET_OBJECT_SIZE, object.rect.height + preview.deltaY),
  };
}
