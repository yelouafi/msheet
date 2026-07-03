import {
  CopyIcon,
  DeleteIcon,
} from "./icons";
import { useState } from "react";
import type {
  CSSProperties,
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
  handle: SheetObjectResizeHandle | null;
  id: string;
  mode: "move" | "resize";
  sheetRect: GridSheetObjectViewModel["sheetRect"];
  startX: number;
  startY: number;
}

type SheetObjectResizeHandle = "n" | "ne" | "e" | "se" | "s" | "sw" | "w" | "nw";

interface SheetObjectDragPreview {
  deltaX: number;
  deltaY: number;
  handle: SheetObjectResizeHandle | null;
  mode: SheetObjectDragState["mode"];
}

const MIN_SHEET_OBJECT_SIZE = 24;

const RESIZE_HANDLES: readonly {
  cursor: string;
  handle: SheetObjectResizeHandle;
  style: CSSProperties;
}[] = [
  { cursor: "nwse-resize", handle: "nw", style: { left: -4, top: -4 } },
  { cursor: "ns-resize", handle: "n", style: { left: "50%", top: -4, transform: "translateX(-50%)" } },
  { cursor: "nesw-resize", handle: "ne", style: { right: -4, top: -4 } },
  { cursor: "ew-resize", handle: "e", style: { right: -4, top: "50%", transform: "translateY(-50%)" } },
  { cursor: "nwse-resize", handle: "se", style: { bottom: -4, right: -4 } },
  { cursor: "ns-resize", handle: "s", style: { bottom: -4, left: "50%", transform: "translateX(-50%)" } },
  { cursor: "nesw-resize", handle: "sw", style: { bottom: -4, left: -4 } },
  { cursor: "ew-resize", handle: "w", style: { left: -4, top: "50%", transform: "translateY(-50%)" } },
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
  const [dragPreview, setDragPreview] = useState<SheetObjectDragPreview | null>(null);

  const startDrag = (
    event: ReactPointerEvent<HTMLElement>,
    mode: SheetObjectDragState["mode"],
    handle: SheetObjectResizeHandle | null = null,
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
        : resolveResizeRect(drag.sheetRect, deltaX, deltaY, drag.handle ?? "se");

      dispatch(model.commands.createUpdateAnchorFromSheetRectCommand(drag.id, nextSheetRect));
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
        <ChartObjectContent object={object} />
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

  const nextRect = resolveResizeRect(
    object.rect,
    preview.deltaX,
    preview.deltaY,
    preview.handle ?? "se",
  );
  return nextRect;
}

function resolveResizeRect(
  rect: GridSheetObjectViewModel["rect"],
  deltaX: number,
  deltaY: number,
  handle: SheetObjectResizeHandle,
): GridSheetObjectViewModel["rect"] {
  const right = rect.left + rect.width;
  const bottom = rect.top + rect.height;
  let left = rect.left;
  let top = rect.top;
  let width = rect.width;
  let height = rect.height;

  if (handle.includes("w")) {
    left = Math.min(
      right - MIN_SHEET_OBJECT_SIZE,
      rect.left + deltaX,
    );
    width = right - left;
  } else if (handle.includes("e")) {
    width = Math.max(MIN_SHEET_OBJECT_SIZE, rect.width + deltaX);
  }

  if (handle.includes("n")) {
    top = Math.min(
      bottom - MIN_SHEET_OBJECT_SIZE,
      rect.top + deltaY,
    );
    height = bottom - top;
  } else if (handle.includes("s")) {
    height = Math.max(MIN_SHEET_OBJECT_SIZE, rect.height + deltaY);
  }

  return {
    ...rect,
    left,
    top,
    width,
    height,
  };
}

function ChartObjectContent({ object }: { object: GridSheetObjectViewModel }) {
  const chart = object.chartRenderModel;
  if (!chart || chart.status !== "ready") {
    return <PlaceholderChartContent />;
  }

  return (
    <ColumnChartContent
      chart={chart}
      objectId={object.id}
    />
  );
}

function PlaceholderChartContent() {
  return (
    <div className="flex min-h-0 flex-1 items-center justify-center bg-gradient-to-br from-slate-50 to-white">
      <div className="flex h-[58%] w-[72%] items-end gap-3 border-b border-l border-gray-300 px-4 pb-3">
        <div className="h-[42%] flex-1 rounded-t bg-blue-400" />
        <div className="h-[70%] flex-1 rounded-t bg-emerald-400" />
        <div className="h-[52%] flex-1 rounded-t bg-amber-400" />
        <div className="h-[88%] flex-1 rounded-t bg-rose-400" />
      </div>
    </div>
  );
}

function ColumnChartContent({
  chart,
  objectId,
}: {
  chart: NonNullable<GridSheetObjectViewModel["chartRenderModel"]>;
  objectId: string;
}) {
  return (
    <div
      className="flex min-h-0 flex-1 flex-col bg-white px-3 py-2"
      data-testid={`chart-render-${objectId}`}
    >
      <div
        className="truncate text-center text-[12px] font-medium text-gray-800"
        data-testid={`chart-title-${objectId}`}
      >
        {chart.title}
      </div>
      <div className="mt-2 flex min-h-0 flex-1 flex-col">
        <div className="relative flex min-h-0 flex-1 items-end gap-2 border-b border-l border-gray-300 px-2 pb-1">
          <div className="pointer-events-none absolute left-0 right-0 top-1/3 border-t border-dashed border-gray-200" />
          <div className="pointer-events-none absolute left-0 right-0 top-2/3 border-t border-dashed border-gray-200" />
          {chart.columnGroups.map((group) => (
            <div
              key={`${group.name}:${group.categoryIndex}`}
              className="flex h-full min-w-0 flex-1 items-end justify-center gap-1"
            >
              {group.bars.map((bar) => {
                const height = bar.value === null
                  ? 0
                  : Math.max(2, Math.min(100, bar.heightRatio * 100));
                return (
                  <div
                    key={`${bar.seriesName}:${bar.seriesIndex}`}
                    aria-label={`${bar.seriesName} ${group.name}: ${bar.value ?? "blank"}`}
                    className="min-w-[5px] flex-1 rounded-t"
                    data-testid={`chart-bar-${objectId}-${bar.seriesIndex}-${group.categoryIndex}`}
                    data-value={bar.value ?? ""}
                    style={{
                      backgroundColor: bar.color,
                      height: `${height}%`,
                    }}
                    title={`${bar.seriesName} ${group.name}: ${bar.value ?? ""}`}
                  />
                );
              })}
            </div>
          ))}
        </div>
        <div className="mt-1 flex gap-2 px-2 text-[10px] text-gray-600">
          {chart.columnGroups.map((group) => (
            <div
              key={`${group.name}:${group.categoryIndex}`}
              className="min-w-0 flex-1 truncate text-center"
              data-testid={`chart-category-${objectId}-${group.categoryIndex}`}
              title={group.name}
            >
              {group.name}
            </div>
          ))}
        </div>
      </div>
      {chart.legendItems.length > 0 ? (
        <div className="mt-1 flex flex-wrap justify-center gap-x-3 gap-y-1 text-[10px] text-gray-700">
          {chart.legendItems.map((item) => (
            <div
              key={`${item.name}:${item.seriesIndex}`}
              className="flex min-w-0 items-center gap-1"
              data-testid={`chart-series-${objectId}-${item.seriesIndex}`}
            >
              <span
                className="h-2 w-2 shrink-0 rounded-[2px]"
                style={{ backgroundColor: item.color }}
              />
              <span className="truncate">{item.name}</span>
            </div>
          ))}
        </div>
      ) : null}
    </div>
  );
}
