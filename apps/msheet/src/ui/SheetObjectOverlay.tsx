import { useState } from "react";
import type {
  CSSProperties,
  KeyboardEvent as ReactKeyboardEvent,
  PointerEvent as ReactPointerEvent,
} from "react";
import {
  CopyIcon,
  DeleteIcon,
} from "./icons";
import type {
  GridSheetObjectDragPreview,
  GridSheetObjectOverlayViewModel,
  GridSheetObjectResizeHandle,
  GridSheetObjectViewModel,
} from "./spreadsheet-ui-renderer";
import {
  resolveGridSheetObjectDragPreviewRect,
  resolveGridSheetObjectResizeRect,
} from "./spreadsheet-ui-renderer";
import { ChartSheetObjectContent } from "./ChartSheetObjectContent";
import { PivotSlicerSheetObjectContent } from "./PivotSlicerSheetObjectContent";

interface SheetObjectOverlayProps {
  model: GridSheetObjectOverlayViewModel;
}

interface SheetObjectDragState {
  handle: GridSheetObjectResizeHandle | null;
  id: string;
  mode: "move" | "resize";
  sheetRect: GridSheetObjectViewModel["sheetRect"];
  startX: number;
  startY: number;
}

const RESIZE_HANDLES: readonly {
  cursor: string;
  handle: GridSheetObjectResizeHandle;
  style: CSSProperties;
}[] = [
  { cursor: "nwse-resize", handle: "nw", style: { left: -4, top: -4 } },
  {
    cursor: "ns-resize",
    handle: "n",
    style: { left: "50%", top: -4, transform: "translateX(-50%)" },
  },
  { cursor: "nesw-resize", handle: "ne", style: { right: -4, top: -4 } },
  {
    cursor: "ew-resize",
    handle: "e",
    style: { right: -4, top: "50%", transform: "translateY(-50%)" },
  },
  { cursor: "nwse-resize", handle: "se", style: { bottom: -4, right: -4 } },
  {
    cursor: "ns-resize",
    handle: "s",
    style: { bottom: -4, left: "50%", transform: "translateX(-50%)" },
  },
  { cursor: "nesw-resize", handle: "sw", style: { bottom: -4, left: -4 } },
  {
    cursor: "ew-resize",
    handle: "w",
    style: { left: -4, top: "50%", transform: "translateY(-50%)" },
  },
];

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
  const [dragPreview, setDragPreview] =
    useState<GridSheetObjectDragPreview | null>(null);

  const startDrag = (
    event: ReactPointerEvent<HTMLElement>,
    mode: SheetObjectDragState["mode"],
    handle: GridSheetObjectResizeHandle | null = null,
  ) => {
    event.preventDefault();
    event.stopPropagation();
    event.currentTarget.focus();
    select();

    const drag: SheetObjectDragState = {
      handle,
      id: object.id,
      mode,
      sheetRect: object.sheetRect,
      startX: event.clientX,
      startY: event.clientY,
    };

    let cleanup = () => {};
    const handlePointerMove = (moveEvent: PointerEvent) => {
      moveEvent.preventDefault();
      setDragPreview({
        deltaX: moveEvent.clientX - drag.startX,
        deltaY: moveEvent.clientY - drag.startY,
        handle: drag.handle,
        mode: drag.mode,
      });
    };
    const handlePointerUp = (upEvent: PointerEvent) => {
      const deltaX = upEvent.clientX - drag.startX;
      const deltaY = upEvent.clientY - drag.startY;
      const nextSheetRect = drag.mode === "move"
        ? {
            ...drag.sheetRect,
            left: drag.sheetRect.left + deltaX,
            top: drag.sheetRect.top + deltaY,
          }
        : resolveGridSheetObjectResizeRect(
            drag.sheetRect,
            deltaX,
            deltaY,
            drag.handle ?? "se",
          );

      dispatch(
        model.commands.createUpdateAnchorFromSheetRectCommand(
          drag.id,
          nextSheetRect,
        ),
      );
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
    if (event.target !== event.currentTarget) return;
    if (!object.selected) return;
    if (event.key === "Backspace" || event.key === "Delete") {
      event.preventDefault();
      dispatch(model.commands.createDeleteCommand(object.id));
    }
  };
  const previewRect = resolveGridSheetObjectDragPreviewRect(
    object.rect,
    dragPreview,
  );

  return (
    <div
      role="group"
      tabIndex={0}
      aria-label={object.name}
      data-testid={`sheet-object-${object.id}`}
      className={`pointer-events-auto absolute border bg-white shadow-sm outline-none ${
        object.selected
          ? "border-[#1a73e8]"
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
      <div className="flex h-full flex-col overflow-hidden bg-white">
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
                  dispatch(
                    model.commands.createDuplicateCommand(object.id),
                  );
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
        {object.object.kind === "slicer" ? (
          <PivotSlicerSheetObjectContent
            dispatchCommand={dispatch}
            dispatchCommandAsync={model.commands.dispatchCommandAsync}
            object={object}
            onSelect={select}
          />
        ) : object.object.kind === "image" ? (
          <img
            alt={object.object.image.description ?? object.name}
            className="min-h-0 flex-1 select-none object-fill"
            draggable={false}
            src={`data:${object.object.image.contentType};base64,${object.object.image.data}`}
          />
        ) : (
          <ChartSheetObjectContent
            dispatchCommand={dispatch}
            object={object}
          />
        )}
      </div>
      {object.selected ? (
        <>
          {RESIZE_HANDLES.map(({ cursor, handle, style }) => (
            <button
              key={handle}
              type="button"
              aria-label={`Resize ${handle}`}
              data-testid={`sheet-object-resize-${object.id}-${handle}`}
              className="pointer-events-auto absolute h-[7px] w-[7px] border border-white bg-[#1a73e8] p-0 shadow-none"
              style={{
                ...style,
                cursor,
              }}
              onPointerDown={(event) => startDrag(event, "resize", handle)}
            />
          ))}
        </>
      ) : null}
    </div>
  );
}
