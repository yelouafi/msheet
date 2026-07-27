import {
  CopyIcon,
  DeleteIcon,
} from "./icons";
import { useState } from "react";
import type {
  CSSProperties,
  KeyboardEvent as ReactKeyboardEvent,
  PointerEvent as ReactPointerEvent,
  ReactNode,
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
    <ChartRenderContent chart={chart} objectId={object.id} />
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
  chart: Extract<NonNullable<GridSheetObjectViewModel["chartRenderModel"]>, { kind: "column" }>;
  objectId: string;
}) {
  return (
    <div
      className="flex min-h-0 flex-1 flex-col bg-white px-3 py-2"
      data-testid={`chart-render-${objectId}`}
      data-chart-kind={chart.kind}
    >
      <ChartTitle chart={chart} objectId={objectId} />
      <ChartLegendLayout chart={chart} objectId={objectId}>
        <div className="grid min-h-0 flex-1 grid-cols-[auto_minmax(0,1fr)] grid-rows-[minmax(0,1fr)_auto]">
          {chart.showValueAxis ? (
            <ChartValueAxisLabels chart={chart} objectId={objectId} orientation="vertical" />
          ) : <div />}
          <div className="relative flex min-h-0 gap-2 border-b border-l border-gray-300 px-2 pb-1">
            <ChartValueAxisGridlines chart={chart} objectId={objectId} orientation="horizontal" />
            <ChartAxisCrossingGuide
              axis={chart.valueAxis}
              objectId={objectId}
              orientation="horizontal"
              testIdPrefix="chart-axis"
            />
            {chart.columnGroups.map((group) => (
              <div
                key={`${group.name}:${group.categoryIndex}`}
                className="relative z-10 flex h-full min-w-0 flex-1 justify-center gap-1"
              >
                {group.bars.map((bar) => (
                  <div key={`${bar.seriesName}:${bar.seriesIndex}`} className="relative h-full min-w-[5px] flex-1">
                    <div
                      aria-label={`${bar.seriesName} ${group.name}: ${bar.value ?? "blank"}`}
                      className={`absolute left-0 right-0 ${getColumnBarRadiusClass(bar.direction)}`}
                      data-direction={bar.direction}
                      data-height-ratio={bar.heightRatio}
                      data-fill-color={bar.style.fill.color}
                      data-line-color={bar.style.line.visible ? bar.style.line.color : "none"}
                      data-testid={`chart-bar-${objectId}-${bar.seriesIndex}-${group.categoryIndex}`}
                      data-value={bar.value ?? ""}
                      style={{
                        backgroundColor: toCssColorWithOpacity(
                          bar.style.fill.color,
                          bar.style.fill.opacity,
                        ),
                        borderColor: bar.style.line.visible
                          ? toCssColorWithOpacity(bar.style.line.color, bar.style.line.opacity)
                          : undefined,
                        borderStyle: bar.style.line.visible
                          ? getCssLineStyle(bar.style.line.dash)
                          : undefined,
                        borderWidth: bar.style.line.visible ? bar.style.line.width : undefined,
                        height: toPercent(bar.heightRatio),
                        top: toPercent(bar.topRatio),
                      }}
                      title={`${bar.seriesName} ${group.name}: ${bar.value ?? ""}`}
                    />
                    {bar.value !== null ? (
                      <ChartDataLabel
                        chart={chart}
                        color={bar.style.fill.color}
                        inside={isInsideDataLabelPosition(chart.dataLabelOptions.position)}
                        style={getVerticalBarDataLabelStyle(
                          bar,
                          chart.dataLabelOptions.position,
                          "50%",
                        )}
                        testId={`chart-data-label-${objectId}-${bar.seriesIndex}-${group.categoryIndex}`}
                        text={bar.dataLabelText}
                      />
                    ) : null}
                  </div>
                ))}
              </div>
            ))}
          </div>
          <div />
          {chart.showCategoryAxis ? (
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
          ) : <div />}
        </div>
      </ChartLegendLayout>
    </div>
  );
}

function ChartRenderContent({
  chart,
  objectId,
}: {
  chart: NonNullable<GridSheetObjectViewModel["chartRenderModel"]>;
  objectId: string;
}) {
  switch (chart.kind) {
    case "area":
      return <AreaChartContent chart={chart} objectId={objectId} />;
    case "column":
      return <ColumnChartContent chart={chart} objectId={objectId} />;
    case "combo":
      return <ComboChartContent chart={chart} objectId={objectId} />;
    case "bar":
      return <BarChartContent chart={chart} objectId={objectId} />;
    case "line":
      return <LineChartContent chart={chart} objectId={objectId} />;
    case "pie":
    case "doughnut":
      return <CircularChartContent chart={chart} objectId={objectId} />;
    case "scatter":
      return <ScatterChartContent chart={chart} objectId={objectId} />;
    case "unsupported":
      return <PlaceholderChartContent />;
  }
}

function ComboChartContent({
  chart,
  objectId,
}: {
  chart: Extract<NonNullable<GridSheetObjectViewModel["chartRenderModel"]>, { kind: "combo" }>;
  objectId: string;
}) {
  return chart.orientation === "horizontal"
    ? <HorizontalComboChartContent chart={chart} objectId={objectId} />
    : <VerticalComboChartContent chart={chart} objectId={objectId} />;
}

function VerticalComboChartContent({
  chart,
  objectId,
}: {
  chart: Extract<NonNullable<GridSheetObjectViewModel["chartRenderModel"]>, { kind: "combo" }>;
  objectId: string;
}) {
  const columnBars = chart.columnGroups.flatMap((group) => group.bars);
  const topCategoryAxis = chart.secondaryCategoryAxis?.position === "top"
    ? { axis: chart.secondaryCategoryAxis, axisGroup: "secondary" as const }
    : chart.categoryAxis.position === "top"
      ? { axis: chart.categoryAxis, axisGroup: "primary" as const }
      : null;
  const hasTopAxis = Boolean(chart.secondaryXAxis || topCategoryAxis);
  const bottomCategoryAxis = chart.categoryAxis.position === "bottom"
    ? { axis: chart.categoryAxis, axisGroup: "primary" as const }
    : chart.secondaryCategoryAxis?.position === "bottom"
      ? { axis: chart.secondaryCategoryAxis, axisGroup: "secondary" as const }
      : null;
  return (
    <div
      className="flex min-h-0 flex-1 flex-col bg-white px-3 py-2"
      data-testid={`chart-render-${objectId}`}
      data-chart-kind={chart.kind}
      data-chart-base-kind={chart.chartType}
      data-combo-orientation={chart.orientation}
      data-has-primary-x-axis={Boolean(chart.primaryXAxis)}
      data-has-secondary-category-axis={Boolean(chart.secondaryCategoryAxis)}
      data-has-secondary-axis={Boolean(chart.secondaryValueAxis)}
      data-has-secondary-x-axis={Boolean(chart.secondaryXAxis)}
    >
      <ChartTitle chart={chart} objectId={objectId} />
      <ChartLegendLayout chart={chart} objectId={objectId}>
        <div className="grid min-h-0 flex-1 grid-cols-[auto_minmax(0,1fr)_auto] grid-rows-[auto_minmax(0,1fr)_auto]">
        <div />
        {chart.showCategoryAxis && chart.secondaryXAxis ? (
          <ChartComboNumericXAxisLabels
            axis={chart.secondaryXAxis}
            axisGroup="secondary"
            objectId={objectId}
            position="top"
          />
        ) : chart.showCategoryAxis && topCategoryAxis ? (
          <ChartComboCategoryAxisLabels
            axis={topCategoryAxis.axis}
            axisGroup={topCategoryAxis.axisGroup}
            objectId={objectId}
            position="top"
          />
        ) : <div />}
        <div />
        {chart.showValueAxis ? (
          <ChartComboValueAxisLabels
            axis={chart.valueAxis}
            axisGroup="primary"
            objectId={objectId}
            side="left"
          />
        ) : <div />}
        <div className="relative min-h-0">
          <svg
            className={[
              "h-full w-full overflow-visible border-b border-l border-gray-300",
              chart.secondaryValueAxis ? "border-r" : "",
              hasTopAxis ? "border-t" : "",
            ].join(" ")}
            preserveAspectRatio="none"
            viewBox="0 0 1 1"
          >
            {chart.valueAxis.ticks.map((tick, tickIndex) => (
              tick.isBaseline || chart.showGridlines ? (
                <line
                  key={`${tick.value}:${tickIndex}`}
                  data-testid={`chart-axis-tick-${objectId}-${tickIndex}`}
                  data-value={tick.value}
                  stroke={tick.isBaseline ? "#9ca3af" : "#e5e7eb"}
                  strokeDasharray={tick.isBaseline ? undefined : "0.03 0.03"}
                  strokeWidth={tick.isBaseline ? "0.014" : "0.01"}
                  vectorEffect="non-scaling-stroke"
                  x1="0"
                  x2="1"
                  y1={tick.yRatio}
                  y2={tick.yRatio}
                />
              ) : null
            ))}
            {chart.secondaryXAxis?.ticks.map((tick, tickIndex) => (
              tick.isBaseline || chart.showGridlines ? (
                <line
                  key={`secondary-x:${tick.value}:${tickIndex}`}
                  data-testid={`chart-secondary-x-axis-tick-${objectId}-${tickIndex}`}
                  data-value={tick.value}
                  stroke={tick.isBaseline ? "#9ca3af" : "#e5e7eb"}
                  strokeDasharray={tick.isBaseline ? undefined : "0.03 0.03"}
                  strokeWidth={tick.isBaseline ? "0.014" : "0.01"}
                  vectorEffect="non-scaling-stroke"
                  x1={tick.xRatio}
                  x2={tick.xRatio}
                  y1="0"
                  y2="1"
                />
              ) : null
            ))}
            {chart.primaryXAxis?.ticks.map((tick, tickIndex) => (
              tick.isBaseline || chart.showGridlines ? (
                <line
                  key={`primary-x:${tick.value}:${tickIndex}`}
                  data-testid={`chart-primary-x-axis-tick-${objectId}-${tickIndex}`}
                  data-value={tick.value}
                  stroke={tick.isBaseline ? "#9ca3af" : "#e5e7eb"}
                  strokeDasharray={tick.isBaseline ? undefined : "0.03 0.03"}
                  strokeWidth={tick.isBaseline ? "0.014" : "0.01"}
                  vectorEffect="non-scaling-stroke"
                  x1={tick.xRatio}
                  x2={tick.xRatio}
                  y1="0"
                  y2="1"
                />
              ) : null
            ))}
            <ChartAxisCrossingSvgLine
              axis={chart.valueAxis}
              objectId={objectId}
              orientation="horizontal"
              testIdPrefix="chart-axis"
            />
            {chart.secondaryValueAxis ? (
              <ChartAxisCrossingSvgLine
                axis={chart.secondaryValueAxis}
                objectId={objectId}
                orientation="horizontal"
                testIdPrefix="chart-secondary-axis"
              />
            ) : null}
            {chart.secondaryXAxis ? (
              <ChartAxisCrossingSvgLine
                axis={chart.secondaryXAxis}
                objectId={objectId}
                orientation="vertical"
                testIdPrefix="chart-secondary-x-axis"
              />
            ) : null}
            {chart.primaryXAxis ? (
              <ChartAxisCrossingSvgLine
                axis={chart.primaryXAxis}
                objectId={objectId}
                orientation="vertical"
                testIdPrefix="chart-primary-x-axis"
              />
            ) : null}
            {chart.areaSeries.map((series) => (
              <g
                key={`${series.name}:${series.index}`}
                data-axis-group={series.axisGroup}
                data-testid={`chart-area-${objectId}-${series.index}`}
              >
                {series.areas.map((area, areaIndex) => (
                  <path
                    key={`${series.name}:area:${areaIndex}`}
                    d={area}
                    fill={series.style.fill.color}
                    fillOpacity={series.style.fill.opacity}
                    stroke="none"
                  />
                ))}
                {series.segments.map((segment, segmentIndex) => (
                  <path
                    key={`${series.name}:line:${segmentIndex}`}
                    d={segment}
                    fill="none"
                    stroke={series.style.line.color}
                    strokeDasharray={series.style.line.dashArray}
                    strokeOpacity={series.style.line.opacity}
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    strokeWidth={series.style.line.width}
                    vectorEffect="non-scaling-stroke"
                  />
                ))}
              </g>
            ))}
            {columnBars.map((bar) => (
              <rect
                key={`${bar.seriesName}:${bar.seriesIndex}:${bar.categoryIndex}`}
                aria-label={`${bar.seriesName} ${bar.categoryName}: ${bar.value ?? "blank"}`}
                data-axis-group={bar.axisGroup}
                data-direction={bar.direction}
                data-height-ratio={bar.heightRatio}
                data-fill-color={bar.style.fill.color}
                data-line-color={bar.style.line.visible ? bar.style.line.color : "none"}
                data-testid={`chart-bar-${objectId}-${bar.seriesIndex}-${bar.categoryIndex}`}
                data-value={bar.value ?? ""}
                fill={bar.style.fill.color}
                fillOpacity={bar.style.fill.opacity}
                height={bar.heightRatio}
                rx="0.008"
                stroke={bar.style.line.visible ? bar.style.line.color : "none"}
                strokeDasharray={bar.style.line.dashArray}
                strokeOpacity={bar.style.line.opacity}
                strokeWidth={bar.style.line.visible ? bar.style.line.width : 0}
                vectorEffect="non-scaling-stroke"
                width={bar.columnWidthRatio}
                x={bar.columnLeftRatio}
                y={bar.topRatio}
              />
            ))}
            {chart.lineSeries.map((series) => (
              <g
                key={`${series.name}:${series.index}`}
                data-axis-group={series.axisGroup}
                data-testid={`chart-line-${objectId}-${series.index}`}
              >
                {series.segments.map((segment, segmentIndex) => (
                  <path
                    key={`${series.name}:${segmentIndex}`}
                    d={segment}
                    fill="none"
                    stroke={series.style.line.color}
                    strokeDasharray={series.style.line.dashArray}
                    strokeOpacity={series.style.line.opacity}
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    strokeWidth={series.style.line.width}
                    vectorEffect="non-scaling-stroke"
                  />
                ))}
              </g>
            ))}
            {chart.scatterSeries.map((series) => (
              series.style.line.visible ? (
                <g
                  key={`scatter-line:${series.name}:${series.index}`}
                  data-axis-group={series.axisGroup}
                  data-testid={`chart-scatter-line-${objectId}-${series.index}`}
                >
                  {series.segments.map((segment, segmentIndex) => (
                    <path
                      key={`${series.name}:${segmentIndex}`}
                      d={segment}
                      fill="none"
                      stroke={series.style.line.color}
                      strokeDasharray={series.style.line.dashArray}
                      strokeOpacity={series.style.line.opacity}
                      strokeLinecap="round"
                      strokeLinejoin="round"
                      strokeWidth={series.style.line.width}
                      vectorEffect="non-scaling-stroke"
                    />
                  ))}
                </g>
              ) : null
            ))}
          </svg>
          {[...chart.areaSeries, ...chart.lineSeries].map((series) => (
            series.points.map((point) => point.value === null ? null : (
              <ChartSeriesMarker
                axisGroup={series.axisGroup}
                key={`marker:${series.index}:${point.categoryIndex}`}
                label={`${series.name} ${point.categoryName}: ${point.value}`}
                style={series.style.marker}
                testId={`chart-point-${objectId}-${series.index}-${point.categoryIndex}`}
                value={point.value}
                xRatio={point.xRatio}
                yRatio={point.yRatio}
              />
            ))
          ))}
          {chart.scatterSeries.map((series) => (
            <div
              key={`scatter:${series.index}`}
              className="contents"
              data-axis-group={series.axisGroup}
              data-testid={`chart-scatter-${objectId}-${series.index}`}
            >
              {series.points.map((point) => point.value === null ? null : (
                <ChartSeriesMarker
                  axisGroup={series.axisGroup}
                  key={`${series.index}:${point.categoryIndex}`}
                  label={`${series.name} (${point.xLabel}, ${point.value})`}
                  style={series.style.marker}
                  testId={`chart-point-${objectId}-${series.index}-${point.categoryIndex}`}
                  value={point.value}
                  xRatio={point.xRatio}
                  xValue={point.xValue}
                  yRatio={point.yRatio}
                />
              ))}
            </div>
          ))}
          {chart.dataLabels ? (
            <>
              {columnBars.map((bar) => bar.value === null ? null : (
                <ChartDataLabel
                  chart={chart}
                  color={bar.style.fill.color}
                  inside={isInsideDataLabelPosition(chart.dataLabelOptions.position)}
                  key={`bar:${bar.seriesIndex}:${bar.categoryIndex}`}
                  style={getVerticalBarDataLabelStyle(
                    bar,
                    chart.dataLabelOptions.position,
                    toPercent(bar.columnLeftRatio + bar.columnWidthRatio / 2),
                  )}
                  testId={`chart-data-label-${objectId}-${bar.seriesIndex}-${bar.categoryIndex}`}
                  text={bar.dataLabelText}
                />
              ))}
              {[...chart.areaSeries, ...chart.lineSeries].map((series) => (
                series.points.map((point) => point.value === null ? null : (
                  <ChartDataLabel
                    chart={chart}
                    color={series.style.line.color}
                    inside={chart.dataLabelOptions.position === "center"}
                    key={`point:${series.index}:${point.categoryIndex}`}
                    style={getPointDataLabelStyle(
                      point.xRatio,
                      point.yRatio,
                      chart.dataLabelOptions.position,
                    )}
                    testId={`chart-data-label-${objectId}-${series.index}-${point.categoryIndex}`}
                    text={point.dataLabelText}
                  />
                ))
              ))}
              {chart.scatterSeries.map((series) => (
                series.points.map((point) => point.value === null ? null : (
                  <ChartDataLabel
                    chart={chart}
                    color={series.style.marker.fill.color}
                    inside={chart.dataLabelOptions.position === "center"}
                    key={`scatter-label:${series.index}:${point.categoryIndex}`}
                    style={getPointDataLabelStyle(
                      point.xRatio,
                      point.yRatio,
                      chart.dataLabelOptions.position,
                    )}
                    testId={`chart-data-label-${objectId}-${series.index}-${point.categoryIndex}`}
                    text={point.dataLabelText}
                  />
                ))
              ))}
            </>
          ) : null}
        </div>
        {chart.showValueAxis && chart.secondaryValueAxis ? (
          <ChartComboValueAxisLabels
            axis={chart.secondaryValueAxis}
            axisGroup="secondary"
            objectId={objectId}
            side="right"
          />
        ) : <div />}
        <div />
        {chart.showCategoryAxis && chart.primaryXAxis ? (
          <ChartComboNumericXAxisLabels
            axis={chart.primaryXAxis}
            axisGroup="primary"
            objectId={objectId}
            position="bottom"
          />
        ) : chart.showCategoryAxis && bottomCategoryAxis ? (
          <ChartComboCategoryAxisLabels
            axis={bottomCategoryAxis.axis}
            axisGroup={bottomCategoryAxis.axisGroup}
            objectId={objectId}
            position="bottom"
          />
        ) : <div />}
        <div />
        </div>
      </ChartLegendLayout>
    </div>
  );
}

function HorizontalComboChartContent({
  chart,
  objectId,
}: {
  chart: Extract<NonNullable<GridSheetObjectViewModel["chartRenderModel"]>, { kind: "combo" }>;
  objectId: string;
}) {
  const horizontalBars = chart.barGroups.flatMap((group) => group.bars);
  const leftCategoryAxis = chart.categoryAxis.position === "left"
    ? { axis: chart.categoryAxis, axisGroup: "primary" as const }
    : chart.secondaryCategoryAxis?.position === "left"
      ? { axis: chart.secondaryCategoryAxis, axisGroup: "secondary" as const }
      : null;
  const rightCategoryAxis = chart.secondaryCategoryAxis?.position === "right"
    ? { axis: chart.secondaryCategoryAxis, axisGroup: "secondary" as const }
    : chart.categoryAxis.position === "right"
      ? { axis: chart.categoryAxis, axisGroup: "primary" as const }
      : null;
  return (
    <div
      className="flex min-h-0 flex-1 flex-col bg-white px-3 py-2"
      data-testid={`chart-render-${objectId}`}
      data-chart-kind={chart.kind}
      data-chart-base-kind={chart.chartType}
      data-combo-orientation={chart.orientation}
      data-has-primary-x-axis="false"
      data-has-secondary-category-axis={Boolean(chart.secondaryCategoryAxis)}
      data-has-secondary-axis={Boolean(chart.secondaryValueAxis)}
      data-has-secondary-x-axis="false"
    >
      <ChartTitle chart={chart} objectId={objectId} />
      <ChartLegendLayout chart={chart} objectId={objectId}>
        <div className="grid min-h-0 flex-1 grid-cols-[auto_minmax(0,1fr)_auto] grid-rows-[auto_minmax(0,1fr)_auto]">
        <div />
        {chart.showValueAxis && chart.secondaryValueAxis ? (
          <ChartComboHorizontalValueAxisLabels
            axis={chart.secondaryValueAxis}
            axisGroup="secondary"
            objectId={objectId}
            position="top"
          />
        ) : <div />}
        <div />
        {chart.showCategoryAxis && leftCategoryAxis ? (
          <ChartComboVerticalCategoryAxisLabels
            axis={leftCategoryAxis.axis}
            axisGroup={leftCategoryAxis.axisGroup}
            objectId={objectId}
            side="left"
          />
        ) : <div />}
        <div className="relative min-h-0">
          <svg
            className={[
              "h-full w-full overflow-visible border-b border-l border-gray-300",
              chart.secondaryValueAxis ? "border-t" : "",
              rightCategoryAxis ? "border-r" : "",
            ].join(" ")}
            preserveAspectRatio="none"
            viewBox="0 0 1 1"
          >
            {chart.valueAxis.ticks.map((tick, tickIndex) => (
              tick.isBaseline || chart.showGridlines ? (
                <line
                  key={`${tick.value}:${tickIndex}`}
                  data-testid={`chart-axis-tick-${objectId}-${tickIndex}`}
                  data-value={tick.value}
                  stroke={tick.isBaseline ? "#9ca3af" : "#e5e7eb"}
                  strokeDasharray={tick.isBaseline ? undefined : "0.03 0.03"}
                  strokeWidth={tick.isBaseline ? "0.014" : "0.01"}
                  vectorEffect="non-scaling-stroke"
                  x1={tick.xRatio}
                  x2={tick.xRatio}
                  y1="0"
                  y2="1"
                />
              ) : null
            ))}
            <ChartAxisCrossingSvgLine
              axis={chart.valueAxis}
              objectId={objectId}
              orientation="vertical"
              testIdPrefix="chart-axis"
            />
            {chart.secondaryValueAxis ? (
              <ChartAxisCrossingSvgLine
                axis={chart.secondaryValueAxis}
                objectId={objectId}
                orientation="vertical"
                testIdPrefix="chart-secondary-axis"
              />
            ) : null}
            {horizontalBars.map((bar) => (
              <rect
                key={`${bar.seriesName}:${bar.seriesIndex}:${bar.categoryIndex}`}
                aria-label={`${bar.seriesName} ${bar.categoryName}: ${bar.value ?? "blank"}`}
                data-axis-group={bar.axisGroup}
                data-direction={bar.direction}
                data-testid={`chart-bar-${objectId}-${bar.seriesIndex}-${bar.categoryIndex}`}
                data-value={bar.value ?? ""}
                data-width-ratio={bar.widthRatio}
                fill={bar.style.fill.color}
                fillOpacity={bar.style.fill.opacity}
                height={bar.columnWidthRatio}
                rx="0.008"
                stroke={bar.style.line.visible ? bar.style.line.color : "none"}
                strokeDasharray={bar.style.line.dashArray}
                strokeOpacity={bar.style.line.opacity}
                strokeWidth={bar.style.line.visible ? bar.style.line.width : 0}
                vectorEffect="non-scaling-stroke"
                width={bar.widthRatio}
                x={bar.leftRatio}
                y={bar.columnLeftRatio}
              />
            ))}
            {chart.lineSeries.map((series) => (
              <g
                key={`${series.name}:${series.index}`}
                data-axis-group={series.axisGroup}
                data-testid={`chart-line-${objectId}-${series.index}`}
              >
                {series.segments.map((segment, segmentIndex) => (
                  <path
                    key={`${series.name}:${segmentIndex}`}
                    d={segment}
                    fill="none"
                    stroke={series.style.line.color}
                    strokeDasharray={series.style.line.dashArray}
                    strokeOpacity={series.style.line.opacity}
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    strokeWidth={series.style.line.width}
                    vectorEffect="non-scaling-stroke"
                  />
                ))}
              </g>
            ))}
          </svg>
          {chart.lineSeries.map((series) => (
            series.points.map((point) => point.value === null ? null : (
              <ChartSeriesMarker
                axisGroup={series.axisGroup}
                key={`marker:${series.index}:${point.categoryIndex}`}
                label={`${series.name} ${point.categoryName}: ${point.value}`}
                style={series.style.marker}
                testId={`chart-point-${objectId}-${series.index}-${point.categoryIndex}`}
                value={point.value}
                xRatio={point.xRatio}
                yRatio={point.yRatio}
              />
            ))
          ))}
          {chart.dataLabels ? (
            <>
              {horizontalBars.map((bar) => bar.value === null ? null : (
                <ChartDataLabel
                  chart={chart}
                  color={bar.style.fill.color}
                  inside={isInsideDataLabelPosition(chart.dataLabelOptions.position)}
                  key={`bar:${bar.seriesIndex}:${bar.categoryIndex}`}
                  style={getHorizontalBarDataLabelStyle(
                    bar,
                    chart.dataLabelOptions.position,
                    toPercent(bar.columnLeftRatio + bar.columnWidthRatio / 2),
                  )}
                  testId={`chart-data-label-${objectId}-${bar.seriesIndex}-${bar.categoryIndex}`}
                  text={bar.dataLabelText}
                />
              ))}
              {chart.lineSeries.map((series) => (
                series.points.map((point) => point.value === null ? null : (
                  <ChartDataLabel
                    chart={chart}
                    color={series.style.line.color}
                    inside={chart.dataLabelOptions.position === "center"}
                    key={`point:${series.index}:${point.categoryIndex}`}
                    style={getPointDataLabelStyle(
                      point.xRatio,
                      point.yRatio,
                      chart.dataLabelOptions.position,
                    )}
                    testId={`chart-data-label-${objectId}-${series.index}-${point.categoryIndex}`}
                    text={point.dataLabelText}
                  />
                ))
              ))}
            </>
          ) : null}
        </div>
        {chart.showCategoryAxis && rightCategoryAxis ? (
          <ChartComboVerticalCategoryAxisLabels
            axis={rightCategoryAxis.axis}
            axisGroup={rightCategoryAxis.axisGroup}
            objectId={objectId}
            side="right"
          />
        ) : <div />}
        <div />
        {chart.showValueAxis ? (
          <ChartComboHorizontalValueAxisLabels
            axis={chart.valueAxis}
            axisGroup="primary"
            objectId={objectId}
            position="bottom"
          />
        ) : <div />}
        <div />
        </div>
      </ChartLegendLayout>
    </div>
  );
}

function BarChartContent({
  chart,
  objectId,
}: {
  chart: Extract<NonNullable<GridSheetObjectViewModel["chartRenderModel"]>, { kind: "bar" }>;
  objectId: string;
}) {
  return (
    <div
      className="flex min-h-0 flex-1 flex-col bg-white px-3 py-2"
      data-testid={`chart-render-${objectId}`}
      data-chart-kind={chart.kind}
    >
      <ChartTitle chart={chart} objectId={objectId} />
      <ChartLegendLayout chart={chart} objectId={objectId}>
        <div className="relative flex min-h-0 flex-1 flex-col gap-1 border-b border-l border-gray-300 py-1 pl-1">
          <ChartValueAxisGridlines chart={chart} objectId={objectId} orientation="vertical" />
          <ChartAxisCrossingGuide
            axis={chart.valueAxis}
            objectId={objectId}
            orientation="vertical"
            testIdPrefix="chart-axis"
          />
          {chart.barGroups.map((group) => (
            <div
              key={`${group.name}:${group.categoryIndex}`}
              className={`relative z-10 grid min-h-0 flex-1 items-center gap-2 ${
                chart.showCategoryAxis ? "grid-cols-[44px_minmax(0,1fr)]" : "grid-cols-[minmax(0,1fr)]"
              }`}
            >
              {chart.showCategoryAxis ? (
                <div
                  className="truncate text-right text-[10px] text-gray-600"
                  data-testid={`chart-category-${objectId}-${group.categoryIndex}`}
                  title={group.name}
                >
                  {group.name}
                </div>
              ) : null}
              <div className="flex min-w-0 flex-col gap-1">
                {group.bars.map((bar) => (
                  <div key={`${bar.seriesName}:${bar.seriesIndex}`} className="relative h-[7px]">
                    <div
                      aria-label={`${bar.seriesName} ${group.name}: ${bar.value ?? "blank"}`}
                      className={`absolute top-0 h-full ${getHorizontalBarRadiusClass(bar.direction)}`}
                      data-direction={bar.direction}
                      data-testid={`chart-bar-${objectId}-${bar.seriesIndex}-${group.categoryIndex}`}
                      data-value={bar.value ?? ""}
                      data-width-ratio={bar.widthRatio}
                      style={{
                        backgroundColor: toCssColorWithOpacity(
                          bar.style.fill.color,
                          bar.style.fill.opacity,
                        ),
                        borderColor: bar.style.line.visible
                          ? toCssColorWithOpacity(bar.style.line.color, bar.style.line.opacity)
                          : undefined,
                        borderStyle: bar.style.line.visible
                          ? getCssLineStyle(bar.style.line.dash)
                          : undefined,
                        borderWidth: bar.style.line.visible ? bar.style.line.width : undefined,
                        left: toPercent(bar.leftRatio),
                        width: toPercent(bar.widthRatio),
                      }}
                      title={`${bar.seriesName} ${group.name}: ${bar.value ?? ""}`}
                    />
                    {bar.value !== null ? (
                      <ChartDataLabel
                        chart={chart}
                        color={bar.style.fill.color}
                        inside={isInsideDataLabelPosition(chart.dataLabelOptions.position)}
                        style={getHorizontalBarDataLabelStyle(
                          bar,
                          chart.dataLabelOptions.position,
                        )}
                        testId={`chart-data-label-${objectId}-${bar.seriesIndex}-${group.categoryIndex}`}
                        text={bar.dataLabelText}
                      />
                    ) : null}
                  </div>
                ))}
              </div>
            </div>
          ))}
        </div>
        {chart.showValueAxis ? (
          <ChartValueAxisLabels chart={chart} objectId={objectId} orientation="horizontal" />
        ) : null}
      </ChartLegendLayout>
    </div>
  );
}

function LineChartContent({
  chart,
  objectId,
}: {
  chart: Extract<NonNullable<GridSheetObjectViewModel["chartRenderModel"]>, { kind: "line" }>;
  objectId: string;
}) {
  return (
    <div
      className="flex min-h-0 flex-1 flex-col bg-white px-3 py-2"
      data-testid={`chart-render-${objectId}`}
      data-chart-kind={chart.kind}
    >
      <ChartTitle chart={chart} objectId={objectId} />
      <ChartLegendLayout chart={chart} objectId={objectId}>
        <div className="grid min-h-0 flex-1 grid-cols-[auto_minmax(0,1fr)] grid-rows-[minmax(0,1fr)_auto]">
          {chart.showValueAxis ? (
            <ChartValueAxisLabels chart={chart} objectId={objectId} orientation="vertical" />
          ) : <div />}
          <div className="relative min-h-0">
            <svg
              className="h-full w-full overflow-visible border-b border-l border-gray-300"
              preserveAspectRatio="none"
              viewBox="0 0 1 1"
            >
              {chart.valueAxis.ticks.map((tick, tickIndex) => (
                tick.isBaseline || chart.showGridlines ? (
                  <line
                    key={`${tick.value}:${tickIndex}`}
                    data-testid={`chart-axis-tick-${objectId}-${tickIndex}`}
                    data-value={tick.value}
                    stroke={tick.isBaseline ? "#9ca3af" : "#e5e7eb"}
                    strokeDasharray={tick.isBaseline ? undefined : "0.03 0.03"}
                    strokeWidth={tick.isBaseline ? "0.014" : "0.01"}
                    vectorEffect="non-scaling-stroke"
                    x1="0"
                    x2="1"
                    y1={tick.yRatio}
                    y2={tick.yRatio}
                  />
                ) : null
              ))}
              <ChartAxisCrossingSvgLine
                axis={chart.valueAxis}
                objectId={objectId}
                orientation="horizontal"
                testIdPrefix="chart-axis"
              />
              {chart.lineSeries.map((series) => (
                <g key={`${series.name}:${series.index}`} data-testid={`chart-line-${objectId}-${series.index}`}>
                  {series.segments.map((segment, segmentIndex) => (
                    <path
                      key={`${series.name}:${segmentIndex}`}
                      d={segment}
                      fill="none"
                      stroke={series.style.line.color}
                      strokeDasharray={series.style.line.dashArray}
                      strokeOpacity={series.style.line.opacity}
                      strokeLinecap="round"
                      strokeLinejoin="round"
                      strokeWidth={series.style.line.width}
                      vectorEffect="non-scaling-stroke"
                    />
                  ))}
                </g>
              ))}
            </svg>
            {chart.lineSeries.map((series) => (
              series.points.map((point) => point.value === null ? null : (
                <ChartSeriesMarker
                  axisGroup={series.axisGroup}
                  key={`${series.name}:${point.categoryIndex}`}
                  label={`${series.name} ${point.categoryName}: ${point.value}`}
                  style={series.style.marker}
                  testId={`chart-point-${objectId}-${series.index}-${point.categoryIndex}`}
                  value={point.value}
                  xRatio={point.xRatio}
                  yRatio={point.yRatio}
                />
              ))
            ))}
            {chart.dataLabels ? chart.lineSeries.map((series) => (
              series.points.map((point) => point.value === null ? null : (
                <ChartDataLabel
                  chart={chart}
                  color={series.style.line.color}
                  inside={chart.dataLabelOptions.position === "center"}
                  key={`${series.name}:${series.index}:${point.categoryIndex}`}
                  style={getPointDataLabelStyle(
                    point.xRatio,
                    point.yRatio,
                    chart.dataLabelOptions.position,
                  )}
                  testId={`chart-data-label-${objectId}-${series.index}-${point.categoryIndex}`}
                  text={point.dataLabelText}
                />
              ))
            )) : null}
          </div>
          <div />
          {chart.showCategoryAxis ? (
            <ChartCategoryLabels chart={chart} objectId={objectId} />
          ) : <div />}
        </div>
      </ChartLegendLayout>
    </div>
  );
}

function AreaChartContent({
  chart,
  objectId,
}: {
  chart: Extract<NonNullable<GridSheetObjectViewModel["chartRenderModel"]>, { kind: "area" }>;
  objectId: string;
}) {
  return (
    <div
      className="flex min-h-0 flex-1 flex-col bg-white px-3 py-2"
      data-testid={`chart-render-${objectId}`}
      data-chart-kind={chart.kind}
    >
      <ChartTitle chart={chart} objectId={objectId} />
      <ChartLegendLayout chart={chart} objectId={objectId}>
        <div className="grid min-h-0 flex-1 grid-cols-[auto_minmax(0,1fr)] grid-rows-[minmax(0,1fr)_auto]">
        {chart.showValueAxis ? (
          <ChartValueAxisLabels chart={chart} objectId={objectId} orientation="vertical" />
        ) : <div />}
        <div className="relative min-h-0">
          <svg
            className="h-full w-full overflow-visible border-b border-l border-gray-300"
            preserveAspectRatio="none"
            viewBox="0 0 1 1"
          >
            {chart.valueAxis.ticks.map((tick, tickIndex) => (
              tick.isBaseline || chart.showGridlines ? (
                <line
                  key={`${tick.value}:${tickIndex}`}
                  data-testid={`chart-axis-tick-${objectId}-${tickIndex}`}
                  data-value={tick.value}
                  stroke={tick.isBaseline ? "#9ca3af" : "#e5e7eb"}
                  strokeDasharray={tick.isBaseline ? undefined : "0.03 0.03"}
                  strokeWidth={tick.isBaseline ? "0.014" : "0.01"}
                  vectorEffect="non-scaling-stroke"
                  x1="0"
                  x2="1"
                  y1={tick.yRatio}
                  y2={tick.yRatio}
                />
              ) : null
            ))}
            <ChartAxisCrossingSvgLine
              axis={chart.valueAxis}
              objectId={objectId}
              orientation="horizontal"
              testIdPrefix="chart-axis"
            />
            {chart.areaSeries.map((series) => (
              <g key={`${series.name}:${series.index}`} data-testid={`chart-area-${objectId}-${series.index}`}>
                {series.areas.map((area, areaIndex) => (
                  <path
                    key={`${series.name}:area:${areaIndex}`}
                    d={area}
                    fill={series.style.fill.color}
                    fillOpacity={series.style.fill.opacity}
                    stroke="none"
                  />
                ))}
                {series.segments.map((segment, segmentIndex) => (
                  <path
                    key={`${series.name}:line:${segmentIndex}`}
                    d={segment}
                    fill="none"
                    stroke={series.style.line.color}
                    strokeDasharray={series.style.line.dashArray}
                    strokeOpacity={series.style.line.opacity}
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    strokeWidth={series.style.line.width}
                    vectorEffect="non-scaling-stroke"
                  />
                ))}
              </g>
            ))}
          </svg>
          {chart.areaSeries.map((series) => (
            series.points.map((point) => point.value === null ? null : (
              <ChartSeriesMarker
                axisGroup={series.axisGroup}
                key={`${series.name}:${point.categoryIndex}`}
                label={`${series.name} ${point.categoryName}: ${point.value}`}
                style={series.style.marker}
                testId={`chart-point-${objectId}-${series.index}-${point.categoryIndex}`}
                value={point.value}
                xRatio={point.xRatio}
                yRatio={point.yRatio}
              />
            ))
          ))}
          {chart.dataLabels ? chart.areaSeries.map((series) => (
            series.points.map((point) => point.value === null ? null : (
              <ChartDataLabel
                chart={chart}
                color={series.style.fill.color}
                inside={chart.dataLabelOptions.position === "center"}
                key={`${series.name}:${series.index}:${point.categoryIndex}`}
                style={getPointDataLabelStyle(
                  point.xRatio,
                  point.yRatio,
                  chart.dataLabelOptions.position,
                )}
                testId={`chart-data-label-${objectId}-${series.index}-${point.categoryIndex}`}
                text={point.dataLabelText}
              />
            ))
          )) : null}
        </div>
        <div />
        {chart.showCategoryAxis ? (
          <ChartCategoryLabels chart={chart} objectId={objectId} />
        ) : <div />}
        </div>
      </ChartLegendLayout>
    </div>
  );
}

function CircularChartContent({
  chart,
  objectId,
}: {
  chart: Extract<
    NonNullable<GridSheetObjectViewModel["chartRenderModel"]>,
    { kind: "doughnut" | "pie" }
  >;
  objectId: string;
}) {
  return (
    <div
      className="flex min-h-0 flex-1 flex-col bg-white px-3 py-2"
      data-testid={`chart-render-${objectId}`}
      data-chart-kind={chart.kind}
    >
      <ChartTitle chart={chart} objectId={objectId} />
      <ChartLegendLayout chart={chart} objectId={objectId}>
        <div className="relative flex min-h-0 flex-1 items-center justify-center py-2">
          <svg
            className="h-full min-h-0 w-full"
            preserveAspectRatio="xMidYMid meet"
            viewBox="-1.28 -1.28 2.56 2.56"
          >
            {chart.slices.map((slice) => (
              <g key={`${slice.seriesIndex}:${slice.categoryIndex}`}>
                <path
                  aria-label={`${slice.categoryName}: ${slice.value}`}
                  d={slice.path}
                  data-percentage={slice.percentage}
                  data-testid={`chart-slice-${objectId}-${slice.categoryIndex}`}
                  data-value={slice.value}
                  fill={slice.color}
                  stroke="#fff"
                  strokeLinejoin="round"
                  strokeWidth="0.018"
                />
                {slice.leaderLine && shouldRenderDataLabel(chart, slice.dataLabelText) ? (
                  <path
                    d={slice.leaderLine}
                    data-testid={`chart-data-label-leader-${objectId}-${slice.seriesIndex}-${slice.categoryIndex}`}
                    fill="none"
                    stroke="#6b7280"
                    strokeWidth="0.012"
                    vectorEffect="non-scaling-stroke"
                  />
                ) : null}
              </g>
            ))}
          </svg>
          {chart.slices.map((slice) => (
            <ChartDataLabel
              chart={chart}
              color={slice.color}
              inside={!slice.leaderLine}
              key={`label:${slice.seriesIndex}:${slice.categoryIndex}`}
              style={{
                left: toPercent(slice.labelXRatio),
                top: toPercent(slice.labelYRatio),
                transform: slice.labelAlign === "left"
                  ? "translate(0, -50%)"
                  : slice.labelAlign === "right"
                    ? "translate(-100%, -50%)"
                    : "translate(-50%, -50%)",
              }}
              testId={`chart-data-label-${objectId}-${slice.seriesIndex}-${slice.categoryIndex}`}
              text={slice.dataLabelText}
            />
          ))}
        </div>
      </ChartLegendLayout>
    </div>
  );
}

function ScatterChartContent({
  chart,
  objectId,
}: {
  chart: Extract<NonNullable<GridSheetObjectViewModel["chartRenderModel"]>, { kind: "scatter" }>;
  objectId: string;
}) {
  return (
    <div
      className="flex min-h-0 flex-1 flex-col bg-white px-3 py-2"
      data-testid={`chart-render-${objectId}`}
      data-chart-kind={chart.kind}
    >
      <ChartTitle chart={chart} objectId={objectId} />
      <ChartLegendLayout chart={chart} objectId={objectId}>
        <div className="grid min-h-0 flex-1 grid-cols-[auto_minmax(0,1fr)] grid-rows-[minmax(0,1fr)_auto]">
        {chart.showValueAxis ? (
          <ChartValueAxisLabels chart={chart} objectId={objectId} orientation="vertical" />
        ) : <div />}
        <div className="relative min-h-0">
          <svg
            className="h-full w-full overflow-visible border-b border-l border-gray-300"
            preserveAspectRatio="none"
            viewBox="0 0 1 1"
          >
            {chart.valueAxis.ticks.map((tick, tickIndex) => (
              tick.isBaseline || chart.showGridlines ? (
                <line
                  key={`y:${tick.value}:${tickIndex}`}
                  data-testid={`chart-axis-tick-${objectId}-${tickIndex}`}
                  data-value={tick.value}
                  stroke={tick.isBaseline ? "#9ca3af" : "#e5e7eb"}
                  strokeDasharray={tick.isBaseline ? undefined : "0.03 0.03"}
                  strokeWidth={tick.isBaseline ? "0.014" : "0.01"}
                  vectorEffect="non-scaling-stroke"
                  x1="0"
                  x2="1"
                  y1={tick.yRatio}
                  y2={tick.yRatio}
                />
              ) : null
            ))}
            {chart.xAxis.ticks.map((tick, tickIndex) => (
              tick.isBaseline || chart.showGridlines ? (
                <line
                  key={`x:${tick.value}:${tickIndex}`}
                  data-testid={`chart-x-axis-tick-${objectId}-${tickIndex}`}
                  data-value={tick.value}
                  stroke={tick.isBaseline ? "#9ca3af" : "#e5e7eb"}
                  strokeDasharray={tick.isBaseline ? undefined : "0.03 0.03"}
                  strokeWidth={tick.isBaseline ? "0.014" : "0.01"}
                  vectorEffect="non-scaling-stroke"
                  x1={tick.xRatio}
                  x2={tick.xRatio}
                  y1="0"
                  y2="1"
                />
              ) : null
            ))}
            <ChartAxisCrossingSvgLine
              axis={chart.valueAxis}
              objectId={objectId}
              orientation="horizontal"
              testIdPrefix="chart-axis"
            />
            <ChartAxisCrossingSvgLine
              axis={chart.xAxis}
              objectId={objectId}
              orientation="vertical"
              testIdPrefix="chart-x-axis"
            />
            {chart.scatterSeries.map((series) => (
              series.style.line.visible ? (
                <g
                  key={`scatter-line:${series.name}:${series.index}`}
                  data-axis-group={series.axisGroup}
                  data-testid={`chart-scatter-line-${objectId}-${series.index}`}
                >
                  {series.segments.map((segment, segmentIndex) => (
                    <path
                      key={`${series.name}:${segmentIndex}`}
                      d={segment}
                      fill="none"
                      stroke={series.style.line.color}
                      strokeDasharray={series.style.line.dashArray}
                      strokeOpacity={series.style.line.opacity}
                      strokeLinecap="round"
                      strokeLinejoin="round"
                      strokeWidth={series.style.line.width}
                      vectorEffect="non-scaling-stroke"
                    />
                  ))}
                </g>
              ) : null
            ))}
          </svg>
          {chart.scatterSeries.map((series) => (
            <div
              className="contents"
              data-testid={`chart-scatter-${objectId}-${series.index}`}
              key={`${series.name}:${series.index}`}
            >
              {series.points.map((point) => point.value === null ? null : (
                <ChartSeriesMarker
                  axisGroup={series.axisGroup}
                  key={`${series.name}:${point.categoryIndex}`}
                  label={`${series.name} (${point.xLabel}, ${point.value})`}
                  style={series.style.marker}
                  testId={`chart-point-${objectId}-${series.index}-${point.categoryIndex}`}
                  value={point.value}
                  xRatio={point.xRatio}
                  xValue={point.xValue}
                  yRatio={point.yRatio}
                />
              ))}
            </div>
          ))}
          {chart.dataLabels ? chart.scatterSeries.map((series) => (
            series.points.map((point) => point.value === null ? null : (
              <ChartDataLabel
                chart={chart}
                color={series.style.marker.fill.color}
                inside={chart.dataLabelOptions.position === "center"}
                key={`${series.name}:${series.index}:${point.categoryIndex}`}
                style={getPointDataLabelStyle(
                  point.xRatio,
                  point.yRatio,
                  chart.dataLabelOptions.position,
                )}
                testId={`chart-data-label-${objectId}-${series.index}-${point.categoryIndex}`}
                text={point.dataLabelText}
              />
            ))
          )) : null}
        </div>
        <div />
        {chart.showCategoryAxis ? (
          <ChartScatterXAxisLabels chart={chart} objectId={objectId} />
        ) : <div />}
        </div>
      </ChartLegendLayout>
    </div>
  );
}

function ChartCategoryLabels({
  chart,
  objectId,
}: {
  chart: NonNullable<GridSheetObjectViewModel["chartRenderModel"]>;
  objectId: string;
}) {
  return (
    <div className="mt-1 flex gap-2 px-2 text-[10px] text-gray-600">
      {chart.categories.map((category, categoryIndex) => (
        <div
          key={`${category}:${categoryIndex}`}
          className="min-w-0 flex-1 truncate text-center"
          data-testid={`chart-category-${objectId}-${categoryIndex}`}
          title={category}
        >
          {category}
        </div>
      ))}
    </div>
  );
}

function ChartComboCategoryAxisLabels({
  axis,
  axisGroup,
  objectId,
  position,
}: {
  axis: Extract<
    NonNullable<GridSheetObjectViewModel["chartRenderModel"]>,
    { kind: "combo" }
  >["categoryAxis"];
  axisGroup: "primary" | "secondary";
  objectId: string;
  position: "bottom" | "top";
}) {
  const rotated = Math.abs(axis.labelRotation) > 0;
  const axisTestId = axisGroup === "secondary"
    ? `chart-secondary-category-axis-${objectId}`
    : `chart-category-axis-${objectId}`;
  const labelTestId = (categoryIndex: number) => axisGroup === "secondary"
    ? `chart-secondary-category-${objectId}-${categoryIndex}`
    : `chart-category-${objectId}-${categoryIndex}`;

  return (
    <div
      className="relative shrink-0 text-[10px] text-gray-600"
      data-testid={axisTestId}
      data-axis-position={position}
      data-axis-reversed={axis.reverse}
      style={{ height: rotated ? 38 : 18 }}
    >
      {axis.labels.map((label) => (
        <span
          key={`${label.label}:${label.categoryIndex}`}
          className={[
            "absolute max-w-24 truncate whitespace-nowrap",
            position === "top" ? "bottom-1" : "top-1",
          ].join(" ")}
          data-category-index={label.categoryIndex}
          data-testid={labelTestId(label.categoryIndex)}
          data-x-ratio={label.xRatio}
          style={{
            left: toPercent(label.xRatio),
            transform: `translateX(-50%) rotate(${axis.labelRotation}deg)`,
            transformOrigin: position === "top" ? "bottom center" : "top center",
          }}
          title={label.label}
        >
          {label.label}
        </span>
      ))}
    </div>
  );
}

function ChartComboVerticalCategoryAxisLabels({
  axis,
  axisGroup,
  objectId,
  side,
}: {
  axis: Extract<
    NonNullable<GridSheetObjectViewModel["chartRenderModel"]>,
    { kind: "combo" }
  >["categoryAxis"];
  axisGroup: "primary" | "secondary";
  objectId: string;
  side: "left" | "right";
}) {
  const axisTestId = axisGroup === "secondary"
    ? `chart-secondary-category-axis-${objectId}`
    : `chart-category-axis-${objectId}`;
  const labelTestId = (categoryIndex: number) => axisGroup === "secondary"
    ? `chart-secondary-category-${objectId}-${categoryIndex}`
    : `chart-category-${objectId}-${categoryIndex}`;

  return (
    <div
      className="relative w-[52px] shrink-0 text-[10px] text-gray-600"
      data-testid={axisTestId}
      data-axis-position={side}
      data-axis-reversed={axis.reverse}
    >
      {axis.labels.map((label) => (
        <span
          key={`${label.label}:${label.categoryIndex}`}
          className={[
            "absolute max-w-[48px] -translate-y-1/2 truncate whitespace-nowrap",
            side === "left" ? "right-1 text-right" : "left-1 text-left",
          ].join(" ")}
          data-category-index={label.categoryIndex}
          data-testid={labelTestId(label.categoryIndex)}
          data-y-ratio={label.yRatio}
          style={{ top: toPercent(label.yRatio) }}
          title={label.label}
        >
          {label.label}
        </span>
      ))}
    </div>
  );
}

function ChartComboHorizontalValueAxisLabels({
  axis,
  axisGroup,
  objectId,
  position,
}: {
  axis: Extract<
    NonNullable<GridSheetObjectViewModel["chartRenderModel"]>,
    { kind: "combo" }
  >["valueAxis"];
  axisGroup: "primary" | "secondary";
  objectId: string;
  position: "bottom" | "top";
}) {
  const testIdPrefix = axisGroup === "secondary"
    ? "chart-secondary-value"
    : "chart-value";
  return (
    <div
      className="relative h-[18px] shrink-0 text-[9px] text-gray-500"
      data-axis-position={position}
      data-testid={`${testIdPrefix}-axis-${objectId}`}
    >
      {axis.ticks.map((tick, tickIndex) => (
        <span
          key={`${tick.value}:${tickIndex}`}
          className={[
            "absolute whitespace-nowrap leading-none",
            position === "top" ? "bottom-1" : "top-1",
          ].join(" ")}
          data-testid={`${testIdPrefix}-label-${objectId}-${tickIndex}`}
          data-value={tick.value}
          style={{
            left: toPercent(tick.xRatio),
            transform: getHorizontalAxisLabelTransform(tick.xRatio),
          }}
        >
          {tick.label}
        </span>
      ))}
    </div>
  );
}

function ChartComboNumericXAxisLabels({
  axis,
  axisGroup,
  objectId,
  position,
}: {
  axis: Extract<
    NonNullable<GridSheetObjectViewModel["chartRenderModel"]>,
    { kind: "combo" }
  >["valueAxis"];
  axisGroup: "primary" | "secondary";
  objectId: string;
  position: "bottom" | "top";
}) {
  const testIdPrefix = axisGroup === "secondary"
    ? "chart-secondary-x-value"
    : "chart-primary-x-value";
  return (
    <div
      className="relative h-[18px] shrink-0 text-[9px] text-gray-500"
      data-axis-position={position}
      data-testid={`${testIdPrefix}-axis-${objectId}`}
    >
      {axis.ticks.map((tick, tickIndex) => (
        <span
          key={`${tick.value}:${tickIndex}`}
          className={[
            "absolute whitespace-nowrap leading-none",
            position === "top" ? "bottom-1" : "top-1",
          ].join(" ")}
          data-testid={`${testIdPrefix}-label-${objectId}-${tickIndex}`}
          data-value={tick.value}
          style={{
            left: toPercent(tick.xRatio),
            transform: getHorizontalAxisLabelTransform(tick.xRatio),
          }}
        >
          {tick.label}
        </span>
      ))}
    </div>
  );
}

function ChartScatterXAxisLabels({
  chart,
  objectId,
}: {
  chart: Extract<NonNullable<GridSheetObjectViewModel["chartRenderModel"]>, { kind: "scatter" }>;
  objectId: string;
}) {
  return (
    <div className="relative h-3.5 shrink-0" data-testid={`chart-category-axis-${objectId}`}>
      {chart.xAxis.ticks.map((tick, tickIndex) => (
        <span
          key={`${tick.value}:${tickIndex}`}
          className="absolute top-0.5 whitespace-nowrap text-[9px] leading-none text-gray-500"
          data-testid={`chart-category-label-${objectId}-${tickIndex}`}
          style={{
            left: toPercent(tick.xRatio),
            transform: getHorizontalAxisLabelTransform(tick.xRatio),
          }}
        >
          {tick.label}
        </span>
      ))}
    </div>
  );
}

function ChartAxisCrossingSvgLine({
  axis,
  objectId,
  orientation,
  testIdPrefix,
}: {
  axis: NonNullable<GridSheetObjectViewModel["chartRenderModel"]>["valueAxis"];
  objectId: string;
  orientation: "horizontal" | "vertical";
  testIdPrefix: string;
}) {
  return (
    <line
      data-testid={`${testIdPrefix}-crossing-${objectId}`}
      data-axis-scale={axis.scale}
      data-crossing-value={axis.crossingValue}
      stroke="#9ca3af"
      strokeWidth="0.014"
      vectorEffect="non-scaling-stroke"
      x1={orientation === "horizontal" ? 0 : axis.crossingXRatio}
      x2={orientation === "horizontal" ? 1 : axis.crossingXRatio}
      y1={orientation === "horizontal" ? axis.crossingYRatio : 0}
      y2={orientation === "horizontal" ? axis.crossingYRatio : 1}
    />
  );
}

function ChartAxisCrossingGuide({
  axis,
  objectId,
  orientation,
  testIdPrefix,
}: {
  axis: NonNullable<GridSheetObjectViewModel["chartRenderModel"]>["valueAxis"];
  objectId: string;
  orientation: "horizontal" | "vertical";
  testIdPrefix: string;
}) {
  return (
    <div
      className={[
        "pointer-events-none absolute z-[1]",
        orientation === "horizontal"
          ? "left-0 right-0 border-t border-gray-400"
          : "bottom-0 top-0 border-l border-gray-400",
      ].join(" ")}
      data-testid={`${testIdPrefix}-crossing-${objectId}`}
      data-axis-scale={axis.scale}
      data-crossing-value={axis.crossingValue}
      style={orientation === "horizontal"
        ? { top: toPercent(axis.crossingYRatio) }
        : { left: toPercent(axis.crossingXRatio) }}
    />
  );
}

function ChartValueAxisGridlines({
  chart,
  objectId,
  orientation,
}: {
  chart: NonNullable<GridSheetObjectViewModel["chartRenderModel"]>;
  objectId: string;
  orientation: "horizontal" | "vertical";
}) {
  return (
    <>
      {chart.valueAxis.ticks.map((tick, tickIndex) => (
        tick.isBaseline || chart.showGridlines ? (
          <div
            key={`${tick.value}:${tickIndex}`}
            className={[
              "pointer-events-none absolute",
              orientation === "horizontal"
                ? "left-0 right-0 border-t"
                : "bottom-0 top-0 border-l",
              tick.isBaseline
                ? "border-gray-400"
                : "border-dashed border-gray-200",
            ].join(" ")}
            data-testid={`chart-axis-tick-${objectId}-${tickIndex}`}
            data-value={tick.value}
            style={orientation === "horizontal"
              ? { top: toPercent(tick.yRatio) }
              : { left: toPercent(tick.xRatio) }}
            title={tick.label}
          />
        ) : null
      ))}
    </>
  );
}

function ChartValueAxisLabels({
  chart,
  objectId,
  orientation,
}: {
  chart: NonNullable<GridSheetObjectViewModel["chartRenderModel"]>;
  objectId: string;
  orientation: "horizontal" | "vertical";
}) {
  if (orientation === "horizontal") {
    return (
      <div className="relative h-3.5 shrink-0" data-testid={`chart-value-axis-${objectId}`}>
        {chart.valueAxis.ticks.map((tick, tickIndex) => (
          <span
            key={`${tick.value}:${tickIndex}`}
            className="absolute top-0.5 whitespace-nowrap text-[9px] leading-none text-gray-500"
            data-testid={`chart-value-label-${objectId}-${tickIndex}`}
            style={{
              left: toPercent(tick.xRatio),
              transform: getHorizontalAxisLabelTransform(tick.xRatio),
            }}
          >
            {tick.label}
          </span>
        ))}
      </div>
    );
  }

  const longestLabel = chart.valueAxis.ticks.reduce((longest, tick) => (
    tick.label.length > longest.length ? tick.label : longest
  ), "");

  return (
    <div className="relative min-w-6 shrink-0 pb-1" data-testid={`chart-value-axis-${objectId}`}>
      <span aria-hidden className="invisible block whitespace-nowrap pr-1 text-[9px] leading-none">
        {longestLabel}
      </span>
      {chart.valueAxis.ticks.map((tick, tickIndex) => (
        <span
          key={`${tick.value}:${tickIndex}`}
          className="absolute right-1 -translate-y-1/2 whitespace-nowrap text-[9px] leading-none text-gray-500"
          data-testid={`chart-value-label-${objectId}-${tickIndex}`}
          style={{ top: toPercent(tick.yRatio) }}
        >
          {tick.label}
        </span>
      ))}
    </div>
  );
}

function ChartComboValueAxisLabels({
  axis,
  axisGroup,
  objectId,
  side,
}: {
  axis: Extract<
    NonNullable<GridSheetObjectViewModel["chartRenderModel"]>,
    { kind: "combo" }
  >["valueAxis"];
  axisGroup: "primary" | "secondary";
  objectId: string;
  side: "left" | "right";
}) {
  const longestLabel = axis.ticks.reduce((longest, tick) => (
    tick.label.length > longest.length ? tick.label : longest
  ), "");
  const testIdPrefix = axisGroup === "secondary"
    ? "chart-secondary-value"
    : "chart-value";

  return (
    <div
      className="relative min-w-6 shrink-0 pb-1"
      data-testid={`${testIdPrefix}-axis-${objectId}`}
    >
      <span
        aria-hidden
        className={[
          "invisible block whitespace-nowrap text-[9px] leading-none",
          side === "left" ? "pr-1" : "pl-1",
        ].join(" ")}
      >
        {longestLabel}
      </span>
      {axis.ticks.map((tick, tickIndex) => (
        <span
          key={`${tick.value}:${tickIndex}`}
          className={[
            "absolute -translate-y-1/2 whitespace-nowrap text-[9px] leading-none text-gray-500",
            side === "left" ? "right-1" : "left-1",
          ].join(" ")}
          data-testid={`${testIdPrefix}-label-${objectId}-${tickIndex}`}
          data-value={tick.value}
          style={{ top: toPercent(tick.yRatio) }}
        >
          {tick.label}
        </span>
      ))}
    </div>
  );
}

function ChartTitle({
  chart,
  objectId,
}: {
  chart: NonNullable<GridSheetObjectViewModel["chartRenderModel"]>;
  objectId: string;
}) {
  if (!chart.showTitle || !chart.title) return null;
  return (
    <div
      className="truncate text-center text-[12px] font-medium text-gray-800"
      data-testid={`chart-title-${objectId}`}
    >
      {chart.title}
    </div>
  );
}

function getColumnBarRadiusClass(direction: "blank" | "negative" | "positive" | "zero"): string {
  if (direction === "negative") return "rounded-b";
  if (direction === "positive") return "rounded-t";
  return "";
}

function getHorizontalBarRadiusClass(direction: "blank" | "negative" | "positive" | "zero"): string {
  if (direction === "negative") return "rounded-l";
  if (direction === "positive") return "rounded-r";
  return "";
}

function toPercent(ratio: number): string {
  return `${Math.max(0, Math.min(1, ratio)) * 100}%`;
}

function getHorizontalAxisLabelTransform(xRatio: number): string {
  if (xRatio <= 0) return "translateX(0)";
  if (xRatio >= 1) return "translateX(-100%)";
  return "translateX(-50%)";
}

interface ChartDataLabelProps {
  chart: NonNullable<GridSheetObjectViewModel["chartRenderModel"]>;
  color: string;
  inside?: boolean;
  style: CSSProperties;
  testId: string;
  text: string;
}

type ChartSeriesMarkerStyle =
  NonNullable<GridSheetObjectViewModel["chartRenderModel"]>["series"][number]["style"]["marker"];

function ChartSeriesMarker({
  axisGroup,
  label,
  style,
  testId,
  value,
  xRatio,
  xValue,
  yRatio,
}: {
  axisGroup?: "primary" | "secondary";
  label: string;
  style: ChartSeriesMarkerStyle;
  testId: string;
  value: number;
  xRatio: number;
  xValue?: number;
  yRatio: number;
}) {
  if (!style.visible) return null;
  const common = {
    fill: style.fill.color,
    fillOpacity: style.fill.opacity,
    stroke: style.line.visible ? style.line.color : "none",
    strokeDasharray: style.line.dashArray,
    strokeOpacity: style.line.opacity,
    strokeWidth: style.line.width,
  };
  return (
    <svg
      aria-label={label}
      className="pointer-events-none absolute z-10 overflow-visible"
      data-axis-group={axisGroup}
      data-marker-fill={style.fill.color}
      data-marker-line={style.line.visible ? style.line.color : "none"}
      data-marker-shape={style.shape}
      data-marker-size={style.size}
      data-testid={testId}
      data-value={value}
      data-x-value={xValue}
      height={style.size}
      style={{
        left: toPercent(xRatio),
        top: toPercent(yRatio),
        transform: "translate(-50%, -50%)",
      }}
      viewBox="0 0 10 10"
      width={style.size}
    >
      {style.shape === "circle" ? (
        <circle cx="5" cy="5" r="4" {...common} />
      ) : style.shape === "square" ? (
        <rect height="8" rx="0.7" width="8" x="1" y="1" {...common} />
      ) : style.shape === "diamond" ? (
        <polygon points="5,0.7 9.3,5 5,9.3 0.7,5" {...common} />
      ) : style.shape === "triangle" ? (
        <polygon points="5,0.6 9.4,9 0.6,9" {...common} />
      ) : style.shape === "dash" ? (
        <line x1="1" x2="9" y1="5" y2="5" {...common} fill="none" />
      ) : style.shape === "dot" ? (
        <circle cx="5" cy="5" r="1.8" {...common} />
      ) : style.shape === "plus" ? (
        <path d="M 5 1 L 5 9 M 1 5 L 9 5" {...common} fill="none" />
      ) : style.shape === "x" ? (
        <path d="M 1.4 1.4 L 8.6 8.6 M 8.6 1.4 L 1.4 8.6" {...common} fill="none" />
      ) : style.shape === "star" ? (
        <polygon
          points="5,0.5 6.35,3.3 9.45,3.65 7.15,5.75 7.8,8.85 5,7.3 2.2,8.85 2.85,5.75 0.55,3.65 3.65,3.3"
          {...common}
        />
      ) : null}
    </svg>
  );
}

function ChartDataLabel({
  chart,
  color,
  inside = false,
  style,
  testId,
  text,
}: ChartDataLabelProps) {
  const showLegendKey = chart.dataLabelOptions.showLegendKey;
  if (!shouldRenderDataLabel(chart, text)) return null;
  const callout = chart.dataLabelOptions.position === "callout";
  return (
    <span
      aria-label={text || undefined}
      className={[
        "pointer-events-none absolute z-20 flex max-w-[180px] items-center gap-1 text-[9px] leading-tight",
        callout
          ? "rounded border border-gray-200 bg-white/95 px-1 py-0.5 text-gray-700 shadow-sm"
          : inside
            ? "text-white drop-shadow-sm"
            : "text-gray-700",
      ].join(" ")}
      data-label-text={text}
      data-position={chart.dataLabelOptions.position}
      data-show-legend-key={showLegendKey}
      data-testid={testId}
      style={style}
      title={text || undefined}
    >
      {showLegendKey ? (
        <span
          className="h-2 w-2 shrink-0 rounded-[2px] border border-white/80"
          data-testid={`${testId}-legend-key`}
          style={{ backgroundColor: color }}
        />
      ) : null}
      {text ? <span className="min-w-0 whitespace-pre-line">{text}</span> : null}
    </span>
  );
}

function getCssLineStyle(
  dash: NonNullable<GridSheetObjectViewModel["chartRenderModel"]>["series"][number]["style"]["line"]["dash"],
): CSSProperties["borderStyle"] {
  if (dash === "dot") return "dotted";
  if (dash === "solid") return "solid";
  return "dashed";
}

function toCssColorWithOpacity(color: string, opacity: number): string {
  if (opacity >= 1) return color;
  const match = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(color);
  if (!match) return color;
  const red = Number.parseInt(match[1]!, 16);
  const green = Number.parseInt(match[2]!, 16);
  const blue = Number.parseInt(match[3]!, 16);
  return `rgba(${red}, ${green}, ${blue}, ${opacity})`;
}

function shouldRenderDataLabel(
  chart: NonNullable<GridSheetObjectViewModel["chartRenderModel"]>,
  text: string,
): boolean {
  return chart.dataLabels && (Boolean(text) || chart.dataLabelOptions.showLegendKey);
}

function isInsideDataLabelPosition(
  position: NonNullable<GridSheetObjectViewModel["chartRenderModel"]>["dataLabelOptions"]["position"],
): boolean {
  return position === "center" || position === "insideBase" || position === "insideEnd";
}

function getVerticalBarDataLabelStyle(
  bar: {
    direction: "blank" | "negative" | "positive" | "zero";
    heightRatio: number;
    topRatio: number;
  },
  position: NonNullable<GridSheetObjectViewModel["chartRenderModel"]>["dataLabelOptions"]["position"],
  left: string,
): CSSProperties {
  const endRatio = bar.topRatio + bar.heightRatio;
  if (position === "center") {
    return {
      left,
      top: toPercent(bar.topRatio + bar.heightRatio / 2),
      transform: "translate(-50%, -50%)",
    };
  }
  if (position === "insideBase") {
    return bar.direction === "negative"
      ? { left, top: `calc(${toPercent(bar.topRatio)} + 2px)`, transform: "translate(-50%, 0)" }
      : { left, top: `calc(${toPercent(endRatio)} - 2px)`, transform: "translate(-50%, -100%)" };
  }
  if (position === "insideEnd") {
    return bar.direction === "negative"
      ? { left, top: `calc(${toPercent(endRatio)} - 2px)`, transform: "translate(-50%, -100%)" }
      : { left, top: `calc(${toPercent(bar.topRatio)} + 2px)`, transform: "translate(-50%, 0)" };
  }
  return bar.direction === "negative"
    ? { left, top: `calc(${toPercent(endRatio)} + 2px)`, transform: "translate(-50%, 0)" }
    : { left, top: `calc(${toPercent(bar.topRatio)} - 2px)`, transform: "translate(-50%, -100%)" };
}

function getHorizontalBarDataLabelStyle(
  bar: {
    direction: "blank" | "negative" | "positive" | "zero";
    leftRatio: number;
    widthRatio: number;
  },
  position: NonNullable<GridSheetObjectViewModel["chartRenderModel"]>["dataLabelOptions"]["position"],
  top: string = "50%",
): CSSProperties {
  const endRatio = bar.leftRatio + bar.widthRatio;
  if (position === "center") {
    return {
      left: toPercent(bar.leftRatio + bar.widthRatio / 2),
      top,
      transform: "translate(-50%, -50%)",
    };
  }
  if (position === "insideBase") {
    return bar.direction === "negative"
      ? { left: `calc(${toPercent(endRatio)} - 2px)`, top, transform: "translate(-100%, -50%)" }
      : { left: `calc(${toPercent(bar.leftRatio)} + 2px)`, top, transform: "translate(0, -50%)" };
  }
  if (position === "insideEnd") {
    return bar.direction === "negative"
      ? { left: `calc(${toPercent(bar.leftRatio)} + 2px)`, top, transform: "translate(0, -50%)" }
      : { left: `calc(${toPercent(endRatio)} - 2px)`, top, transform: "translate(-100%, -50%)" };
  }
  return bar.direction === "negative"
    ? { left: `calc(${toPercent(bar.leftRatio)} - 3px)`, top, transform: "translate(-100%, -50%)" }
    : { left: `calc(${toPercent(endRatio)} + 3px)`, top, transform: "translate(0, -50%)" };
}

function getPointDataLabelStyle(
  xRatio: number,
  yRatio: number,
  position: NonNullable<GridSheetObjectViewModel["chartRenderModel"]>["dataLabelOptions"]["position"],
): CSSProperties {
  const transform = position === "center"
    ? "translate(-50%, -50%)"
    : position === "insideBase"
      ? "translate(-50%, 45%)"
      : "translate(-50%, -145%)";
  return {
    left: toPercent(xRatio),
    top: toPercent(yRatio),
    transform,
  };
}

function ChartLegendLayout({
  chart,
  children,
  objectId,
}: {
  chart: NonNullable<GridSheetObjectViewModel["chartRenderModel"]>;
  children: ReactNode;
  objectId: string;
}) {
  const hasLegend = chart.legendItems.length > 0;
  const position = chart.legend.position;
  const usesSideLayout = position === "left" || position === "right";
  const legendBeforePlot = position === "left"
    || position === "top"
    || position === "topRight";
  const plot = (
    <div
      className="flex min-h-0 min-w-0 flex-1 flex-col"
      data-testid={`chart-plot-layout-${objectId}`}
    >
      {children}
    </div>
  );

  return (
    <div
      className={[
        "mt-2 flex min-h-0 min-w-0 flex-1",
        chart.legend.overlay
          ? "relative"
          : usesSideLayout
            ? "flex-row"
            : "flex-col",
      ].join(" ")}
      data-testid={`chart-legend-layout-${objectId}`}
      data-legend-overlay={chart.legend.overlay}
      data-legend-position={position}
      data-legend-visible={hasLegend}
    >
      {!hasLegend || chart.legend.overlay ? plot : (
        <>
          {legendBeforePlot ? <ChartLegend chart={chart} objectId={objectId} /> : null}
          {plot}
          {!legendBeforePlot ? <ChartLegend chart={chart} objectId={objectId} /> : null}
        </>
      )}
      {hasLegend && chart.legend.overlay ? (
        <ChartLegend chart={chart} objectId={objectId} />
      ) : null}
    </div>
  );
}

function ChartLegend({
  chart,
  objectId,
}: {
  chart: NonNullable<GridSheetObjectViewModel["chartRenderModel"]>;
  objectId: string;
}) {
  const position = chart.legend.position;
  const usesSideLayout = position === "left" || position === "right";
  const placementClassName = chart.legend.overlay
    ? position === "left"
      ? "absolute left-1 top-1/2 max-h-[calc(100%-8px)] w-[32%] max-w-[140px] -translate-y-1/2 flex-col justify-center gap-1"
      : position === "right"
        ? "absolute right-1 top-1/2 max-h-[calc(100%-8px)] w-[32%] max-w-[140px] -translate-y-1/2 flex-col justify-center gap-1"
        : position === "bottom"
          ? "absolute bottom-1 left-1/2 max-h-[34%] w-max max-w-[calc(100%-8px)] -translate-x-1/2 flex-wrap justify-center gap-x-3 gap-y-1"
          : position === "topRight"
            ? "absolute right-1 top-1 max-h-[34%] w-max max-w-[calc(100%-8px)] flex-wrap justify-end gap-x-3 gap-y-1"
            : "absolute left-1/2 top-1 max-h-[34%] w-max max-w-[calc(100%-8px)] -translate-x-1/2 flex-wrap justify-center gap-x-3 gap-y-1"
    : usesSideLayout
      ? [
          "h-full basis-[28%] min-w-[68px] max-w-[140px] shrink-0 flex-col justify-center gap-1",
          position === "left" ? "pr-2" : "pl-2",
        ].join(" ")
      : [
          "max-h-[34%] w-full shrink-0 flex-wrap items-center gap-x-3 gap-y-1 px-2 py-1",
          position === "topRight" ? "justify-end" : "justify-center",
        ].join(" ");
  return (
    <div
      className={[
        "pointer-events-none z-30 flex overflow-hidden text-[10px] text-gray-700",
        chart.legend.overlay
          ? "rounded border border-gray-200 bg-white/90 p-1 shadow-sm"
          : "",
        placementClassName,
      ].join(" ")}
      data-testid={`chart-legend-${objectId}`}
      data-overlay={chart.legend.overlay}
      data-position={position}
    >
      {chart.legendItems.map((item) => (
        <div
          key={`${item.name}:${item.seriesIndex}:${item.categoryIndex ?? "series"}`}
          className={[
            "flex min-w-0 items-center gap-1",
            usesSideLayout ? "w-full" : "max-w-[160px]",
          ].join(" ")}
          data-testid={`chart-series-${objectId}-${item.categoryIndex ?? item.seriesIndex}`}
          title={item.name}
        >
          <span
            className="h-2 w-2 shrink-0 rounded-[2px]"
            style={{ backgroundColor: item.color }}
          />
          <span className="truncate">{item.name}</span>
        </div>
      ))}
    </div>
  );
}
