import type { CSSProperties, ReactNode } from "react";
import type {
  GridChartDataLabelPlacementViewModel,
  GridChartDataLabelPosition,
  GridSheetObjectViewModel,
} from "./spreadsheet-ui-renderer";
import {
  createGridHorizontalBarDataLabelPlacement,
  createGridPointDataLabelPlacement,
  createGridVerticalBarDataLabelPlacement,
} from "./spreadsheet-ui-renderer";

export function ChartCategoryLabels({
  chart,
  objectId,
}: {
  chart: NonNullable<GridSheetObjectViewModel["chartViewModel"]>;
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

export function ChartComboCategoryAxisLabels({
  axis,
  axisGroup,
  objectId,
  position,
}: {
  axis: Extract<
    NonNullable<GridSheetObjectViewModel["chartViewModel"]>,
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

export function ChartComboVerticalCategoryAxisLabels({
  axis,
  axisGroup,
  objectId,
  side,
}: {
  axis: Extract<
    NonNullable<GridSheetObjectViewModel["chartViewModel"]>,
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

export function ChartComboHorizontalValueAxisLabels({
  axis,
  axisGroup,
  objectId,
  position,
}: {
  axis: Extract<
    NonNullable<GridSheetObjectViewModel["chartViewModel"]>,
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

export function ChartComboNumericXAxisLabels({
  axis,
  axisGroup,
  objectId,
  position,
}: {
  axis: Extract<
    NonNullable<GridSheetObjectViewModel["chartViewModel"]>,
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

export function ChartScatterXAxisLabels({
  chart,
  objectId,
}: {
  chart: Extract<
    NonNullable<GridSheetObjectViewModel["chartViewModel"]>,
    { kind: "scatter" | "bubble" }
  >;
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

export function ChartAxisCrossingSvgLine({
  axis,
  objectId,
  orientation,
  testIdPrefix,
}: {
  axis: NonNullable<GridSheetObjectViewModel["chartViewModel"]>["valueAxis"];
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

export function ChartAxisCrossingGuide({
  axis,
  objectId,
  orientation,
  testIdPrefix,
}: {
  axis: NonNullable<GridSheetObjectViewModel["chartViewModel"]>["valueAxis"];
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

export function ChartValueAxisGridlines({
  chart,
  objectId,
  orientation,
}: {
  chart: NonNullable<GridSheetObjectViewModel["chartViewModel"]>;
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

export function ChartValueAxisLabels({
  chart,
  objectId,
  orientation,
}: {
  chart: NonNullable<GridSheetObjectViewModel["chartViewModel"]>;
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

export function ChartComboValueAxisLabels({
  axis,
  axisGroup,
  objectId,
  side,
}: {
  axis: Extract<
    NonNullable<GridSheetObjectViewModel["chartViewModel"]>,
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

export function ChartTitle({
  chart,
  objectId,
}: {
  chart: NonNullable<GridSheetObjectViewModel["chartViewModel"]>;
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

export function getColumnBarRadiusClass(direction: "blank" | "negative" | "positive" | "zero"): string {
  if (direction === "negative") return "rounded-b";
  if (direction === "positive") return "rounded-t";
  return "";
}

export function getHorizontalBarRadiusClass(direction: "blank" | "negative" | "positive" | "zero"): string {
  if (direction === "negative") return "rounded-l";
  if (direction === "positive") return "rounded-r";
  return "";
}

export function toPercent(ratio: number): string {
  return `${Math.max(0, Math.min(1, ratio)) * 100}%`;
}

function getHorizontalAxisLabelTransform(xRatio: number): string {
  if (xRatio <= 0) return "translateX(0)";
  if (xRatio >= 1) return "translateX(-100%)";
  return "translateX(-50%)";
}

interface ChartDataLabelProps {
  chart: NonNullable<GridSheetObjectViewModel["chartViewModel"]>;
  color: string;
  inside?: boolean;
  style: CSSProperties;
  testId: string;
  text: string;
}

type ChartSeriesMarkerStyle =
  NonNullable<GridSheetObjectViewModel["chartViewModel"]>["series"][number]["style"]["marker"];

export function ChartSeriesMarker({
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

export function ChartDataLabel({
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

export function getCssLineStyle(
  dash: NonNullable<GridSheetObjectViewModel["chartViewModel"]>["series"][number]["style"]["line"]["dash"],
): CSSProperties["borderStyle"] {
  if (dash === "dot") return "dotted";
  if (dash === "solid") return "solid";
  return "dashed";
}

export function toCssColorWithOpacity(color: string, opacity: number): string {
  if (opacity >= 1) return color;
  const match = /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(color);
  if (!match) return color;
  const red = Number.parseInt(match[1]!, 16);
  const green = Number.parseInt(match[2]!, 16);
  const blue = Number.parseInt(match[3]!, 16);
  return `rgba(${red}, ${green}, ${blue}, ${opacity})`;
}

export function shouldRenderDataLabel(
  chart: NonNullable<GridSheetObjectViewModel["chartViewModel"]>,
  text: string,
): boolean {
  return chart.dataLabels && (Boolean(text) || chart.dataLabelOptions.showLegendKey);
}

export function getVerticalBarDataLabelStyle(
  bar: {
    direction: "blank" | "negative" | "positive" | "zero";
    heightRatio: number;
    topRatio: number;
  },
  position: GridChartDataLabelPosition,
  xRatio: number,
): CSSProperties {
  return getChartDataLabelStyle(
    createGridVerticalBarDataLabelPlacement(bar, position, xRatio),
  );
}

export function getHorizontalBarDataLabelStyle(
  bar: {
    direction: "blank" | "negative" | "positive" | "zero";
    leftRatio: number;
    widthRatio: number;
  },
  position: GridChartDataLabelPosition,
  yRatio = 0.5,
): CSSProperties {
  return getChartDataLabelStyle(
    createGridHorizontalBarDataLabelPlacement(bar, position, yRatio),
  );
}

export function getPointDataLabelStyle(
  xRatio: number,
  yRatio: number,
  position: GridChartDataLabelPosition,
): CSSProperties {
  return getChartDataLabelStyle(
    createGridPointDataLabelPlacement(xRatio, yRatio, position),
  );
}

function getChartDataLabelStyle(
  placement: GridChartDataLabelPlacementViewModel,
): CSSProperties {
  return {
    left: addPixelOffset(toPercent(placement.xRatio), placement.offsetX),
    top: addPixelOffset(toPercent(placement.yRatio), placement.offsetY),
    transform: `translate(${
      toCssTranslate(placement.translateXPercent)
    }, ${toCssTranslate(placement.translateYPercent)})`,
  };
}

function toCssTranslate(percent: number): string {
  return percent === 0 ? "0" : `${percent}%`;
}

function addPixelOffset(value: string, offset: number): string {
  if (offset === 0) return value;
  const operator = offset < 0 ? "-" : "+";
  return `calc(${value} ${operator} ${Math.abs(offset)}px)`;
}

export function ChartLegendLayout({
  chart,
  children,
  objectId,
}: {
  chart: NonNullable<GridSheetObjectViewModel["chartViewModel"]>;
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
  chart: NonNullable<GridSheetObjectViewModel["chartViewModel"]>;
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
