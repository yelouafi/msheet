import {AddIcon} from "./icons";
import {CHART_RENDER_COLORS} from "./spreadsheet-ui-session";
import type {WorkbookChartOverlayViewModel} from "./spreadsheet-ui-renderer";
import {
  isGridBarDataLabelInsidePosition,
  isGridPointDataLabelInsidePosition,
} from "./spreadsheet-ui-renderer";
import {
  ChartAxisCrossingGuide,
  ChartAxisCrossingSvgLine,
  ChartCategoryLabels,
  ChartComboCategoryAxisLabels,
  ChartComboHorizontalValueAxisLabels,
  ChartComboNumericXAxisLabels,
  ChartComboValueAxisLabels,
  ChartComboVerticalCategoryAxisLabels,
  ChartDataLabel,
  ChartLegendLayout,
  ChartScatterXAxisLabels,
  ChartSeriesMarker,
  ChartTitle,
  ChartValueAxisGridlines,
  ChartValueAxisLabels,
  getColumnBarRadiusClass,
  getCssLineStyle,
  getHorizontalBarRadiusClass,
  getHorizontalBarDataLabelStyle,
  getPointDataLabelStyle,
  getVerticalBarDataLabelStyle,
  shouldRenderDataLabel,
  toCssColorWithOpacity,
  toPercent,
} from "./chart-presentation-primitives";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

type ChartRenderViewModel = NonNullable<WorkbookChartOverlayViewModel["objects"][number]["chartViewModel"]>;

export function ChartSheetObjectContentView({
  object,
  displayLanguage,
}: {
  object: {id: string; chartViewModel?: ChartRenderViewModel | null};
  displayLanguage?: DisplayLanguageSetting;
}) {
  const chart = object.chartViewModel;
  if (!chart || chart.status !== "ready") {
    return <PlaceholderChartContent chart={chart} displayLanguage={displayLanguage} />;
  }
  return <ChartRenderContent chart={chart} objectId={object.id} displayLanguage={displayLanguage} />;
}

function PlaceholderChartContent({
  chart,
  displayLanguage,
}: {
  chart?: ChartRenderViewModel | null;
  displayLanguage?: DisplayLanguageSetting;
}) {
  const { t } = getUiStrings(displayLanguage);
  const needsBubbleMapping = chart?.emptyReason === "missingBubbleMapping";
  return (
    <div
      className="flex min-h-0 flex-1 items-center justify-center bg-gradient-to-br from-surface-muted to-surface p-4"
      data-testid="chart-empty-state"
    >
      <div className="max-w-[240px] rounded-dialog border border-dashed border-accent/40 bg-surface/90 px-5 py-4 text-center shadow-sm">
        <div className="mx-auto mb-2 flex h-9 w-9 items-center justify-center rounded-full bg-accent-subtle text-accent" aria-hidden>
          <AddIcon />
        </div>
        <p className="text-control font-semibold text-fg">
          {t(needsBubbleMapping
            ? "chartEditor.pickBubbleMapping"
            : "chartEditor.pickSourceRange")}
        </p>
        <p className="mt-1 text-caption leading-4 text-fg-muted">
          {t(needsBubbleMapping
            ? "chartEditor.pickBubbleMappingHint"
            : "chartEditor.pickSourceHint")}
        </p>
      </div>
    </div>
  );
}

function ColumnChartContent({
  chart,
  objectId,
}: {
  chart: Extract<ChartRenderViewModel, { kind: "column" }>;
  objectId: string;
}) {
  return (
    <div
      className="flex min-h-0 flex-1 flex-col bg-surface px-3 py-2"
      data-testid={`chart-render-${objectId}`}
      data-chart-kind={chart.kind}
    >
      <ChartTitle chart={chart} objectId={objectId} />
      <ChartLegendLayout chart={chart} objectId={objectId}>
        <div className="grid min-h-0 flex-1 grid-cols-[auto_minmax(0,1fr)] grid-rows-[minmax(0,1fr)_auto]">
          {chart.showValueAxis ? (
            <ChartValueAxisLabels chart={chart} objectId={objectId} orientation="vertical" />
          ) : <div />}
          <div className="relative flex min-h-0 gap-2 border-b border-l border-border-strong px-2 pb-1">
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
                        inside={isGridBarDataLabelInsidePosition(chart.dataLabelOptions.position)}
                        style={getVerticalBarDataLabelStyle(
                          bar,
                          chart.dataLabelOptions.position,
                          0.5,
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

export function ChartRenderContent({
  chart,
  objectId,
  displayLanguage,
}: {
  chart: ChartRenderViewModel;
  objectId: string;
  displayLanguage?: DisplayLanguageSetting;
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
    case "bubble":
      return <BubbleChartContent chart={chart} objectId={objectId} />;
    case "unsupported":
      return <PlaceholderChartContent chart={chart} displayLanguage={displayLanguage} />;
  }
}

function ComboChartContent({
  chart,
  objectId,
}: {
  chart: Extract<ChartRenderViewModel, { kind: "combo" }>;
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
  chart: Extract<ChartRenderViewModel, { kind: "combo" }>;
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
      className="flex min-h-0 flex-1 flex-col bg-surface px-3 py-2"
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
              "h-full w-full overflow-visible border-b border-l border-border-strong",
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
                  stroke={tick.isBaseline ? CHART_RENDER_COLORS.axisBaseline : CHART_RENDER_COLORS.gridline}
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
                  stroke={tick.isBaseline ? CHART_RENDER_COLORS.axisBaseline : CHART_RENDER_COLORS.gridline}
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
                  stroke={tick.isBaseline ? CHART_RENDER_COLORS.axisBaseline : CHART_RENDER_COLORS.gridline}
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
                  xValue={point.xValue ?? undefined}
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
                  inside={isGridBarDataLabelInsidePosition(chart.dataLabelOptions.position)}
                  key={`bar:${bar.seriesIndex}:${bar.categoryIndex}`}
                  style={getVerticalBarDataLabelStyle(
                    bar,
                    chart.dataLabelOptions.position,
                    bar.columnLeftRatio + bar.columnWidthRatio / 2,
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
                    inside={isGridPointDataLabelInsidePosition(chart.dataLabelOptions.position)}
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
                    inside={isGridPointDataLabelInsidePosition(chart.dataLabelOptions.position)}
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
  chart: Extract<ChartRenderViewModel, { kind: "combo" }>;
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
      className="flex min-h-0 flex-1 flex-col bg-surface px-3 py-2"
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
              "h-full w-full overflow-visible border-b border-l border-border-strong",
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
                  stroke={tick.isBaseline ? CHART_RENDER_COLORS.axisBaseline : CHART_RENDER_COLORS.gridline}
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
                  inside={isGridBarDataLabelInsidePosition(chart.dataLabelOptions.position)}
                  key={`bar:${bar.seriesIndex}:${bar.categoryIndex}`}
                  style={getHorizontalBarDataLabelStyle(
                    bar,
                    chart.dataLabelOptions.position,
                    bar.columnLeftRatio + bar.columnWidthRatio / 2,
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
                    inside={isGridPointDataLabelInsidePosition(chart.dataLabelOptions.position)}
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
  chart: Extract<ChartRenderViewModel, { kind: "bar" }>;
  objectId: string;
}) {
  return (
    <div
      className="flex min-h-0 flex-1 flex-col bg-surface px-3 py-2"
      data-testid={`chart-render-${objectId}`}
      data-chart-kind={chart.kind}
    >
      <ChartTitle chart={chart} objectId={objectId} />
      <ChartLegendLayout chart={chart} objectId={objectId}>
        <div className="relative flex min-h-0 flex-1 flex-col gap-1 border-b border-l border-border-strong py-1 pl-1">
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
                        inside={isGridBarDataLabelInsidePosition(chart.dataLabelOptions.position)}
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
  chart: Extract<ChartRenderViewModel, { kind: "line" }>;
  objectId: string;
}) {
  return (
    <div
      className="flex min-h-0 flex-1 flex-col bg-surface px-3 py-2"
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
              className="h-full w-full overflow-visible border-b border-l border-border-strong"
              preserveAspectRatio="none"
              viewBox="0 0 1 1"
            >
              {chart.valueAxis.ticks.map((tick, tickIndex) => (
                tick.isBaseline || chart.showGridlines ? (
                  <line
                    key={`${tick.value}:${tickIndex}`}
                    data-testid={`chart-axis-tick-${objectId}-${tickIndex}`}
                    data-value={tick.value}
                    stroke={tick.isBaseline ? CHART_RENDER_COLORS.axisBaseline : CHART_RENDER_COLORS.gridline}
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
                  inside={isGridPointDataLabelInsidePosition(chart.dataLabelOptions.position)}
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
  chart: Extract<ChartRenderViewModel, { kind: "area" }>;
  objectId: string;
}) {
  return (
    <div
      className="flex min-h-0 flex-1 flex-col bg-surface px-3 py-2"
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
            className="h-full w-full overflow-visible border-b border-l border-border-strong"
            preserveAspectRatio="none"
            viewBox="0 0 1 1"
          >
            {chart.valueAxis.ticks.map((tick, tickIndex) => (
              tick.isBaseline || chart.showGridlines ? (
                <line
                  key={`${tick.value}:${tickIndex}`}
                  data-testid={`chart-axis-tick-${objectId}-${tickIndex}`}
                  data-value={tick.value}
                  stroke={tick.isBaseline ? CHART_RENDER_COLORS.axisBaseline : CHART_RENDER_COLORS.gridline}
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
                inside={isGridPointDataLabelInsidePosition(chart.dataLabelOptions.position)}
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
    ChartRenderViewModel,
    { kind: "doughnut" | "pie" }
  >;
  objectId: string;
}) {
  return (
    <div
      className="flex min-h-0 flex-1 flex-col bg-surface px-3 py-2"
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
                  stroke={CHART_RENDER_COLORS.sliceBorder}
                  strokeLinejoin="round"
                  strokeWidth="0.018"
                />
                {slice.leaderLine && shouldRenderDataLabel(chart, slice.dataLabelText) ? (
                  <path
                    d={slice.leaderLine}
                    data-testid={`chart-data-label-leader-${objectId}-${slice.seriesIndex}-${slice.categoryIndex}`}
                    fill="none"
                    stroke={CHART_RENDER_COLORS.leaderLine}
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
  chart: Extract<ChartRenderViewModel, { kind: "scatter" }>;
  objectId: string;
}) {
  return (
    <div
      className="flex min-h-0 flex-1 flex-col bg-surface px-3 py-2"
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
            className="h-full w-full overflow-visible border-b border-l border-border-strong"
            preserveAspectRatio="none"
            viewBox="0 0 1 1"
          >
            {chart.valueAxis.ticks.map((tick, tickIndex) => (
              tick.isBaseline || chart.showGridlines ? (
                <line
                  key={`y:${tick.value}:${tickIndex}`}
                  data-testid={`chart-axis-tick-${objectId}-${tickIndex}`}
                  data-value={tick.value}
                  stroke={tick.isBaseline ? CHART_RENDER_COLORS.axisBaseline : CHART_RENDER_COLORS.gridline}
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
                  stroke={tick.isBaseline ? CHART_RENDER_COLORS.axisBaseline : CHART_RENDER_COLORS.gridline}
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
                  xValue={point.xValue ?? undefined}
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
                inside={isGridPointDataLabelInsidePosition(chart.dataLabelOptions.position)}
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

function BubbleChartContent({
  chart,
  objectId,
}: {
  chart: Extract<ChartRenderViewModel, { kind: "bubble" }>;
  objectId: string;
}) {
  return (
    <div
      className="flex min-h-0 flex-1 flex-col bg-surface px-3 py-2"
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
              className="h-full w-full overflow-visible border-b border-l border-border-strong"
              preserveAspectRatio="none"
              viewBox="0 0 1 1"
            >
              {chart.valueAxis.ticks.map((tick, tickIndex) => (
                tick.isBaseline || chart.showGridlines ? (
                  <line
                    key={`y:${tick.value}:${tickIndex}`}
                    data-testid={`chart-axis-tick-${objectId}-${tickIndex}`}
                    data-value={tick.value}
                    stroke={tick.isBaseline ? CHART_RENDER_COLORS.axisBaseline : CHART_RENDER_COLORS.gridline}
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
                    stroke={tick.isBaseline ? CHART_RENDER_COLORS.axisBaseline : CHART_RENDER_COLORS.gridline}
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
            </svg>
            {chart.bubbleSeries.map((series) => (
              <div
                className="contents"
                data-testid={`chart-bubble-${objectId}-${series.index}`}
                key={`${series.name}:${series.index}`}
              >
                {series.points.map((point) => (
                  <div
                    aria-label={`${series.name} (${point.xLabel}, ${point.valueLabel}), ${point.bubbleSizeLabel}`}
                    className="absolute box-border rounded-full"
                    data-axis-group={series.axisGroup}
                    data-bubble-size={point.bubbleSize}
                    data-radius-ratio={point.radiusRatio}
                    data-testid={`chart-bubble-point-${objectId}-${series.index}-${point.categoryIndex}`}
                    data-value={point.value}
                    data-x-value={point.xValue}
                    key={`${series.name}:${point.categoryIndex}`}
                    style={{
                      aspectRatio: "1",
                      backgroundColor: toCssColorWithOpacity(
                        series.style.fill.color,
                        series.style.fill.opacity,
                      ),
                      borderColor: series.style.line.visible
                        ? toCssColorWithOpacity(series.style.line.color, series.style.line.opacity)
                        : undefined,
                      borderStyle: series.style.line.visible
                        ? getCssLineStyle(series.style.line.dash)
                        : undefined,
                      borderWidth: series.style.line.visible ? series.style.line.width : undefined,
                      left: toPercent(point.xRatio),
                      minHeight: "6px",
                      minWidth: "6px",
                      top: toPercent(point.yRatio),
                      transform: "translate(-50%, -50%)",
                      width: toPercent(point.radiusRatio * 0.18),
                    }}
                    title={`${series.name} (${point.xLabel}, ${point.valueLabel}), ${point.bubbleSizeLabel}`}
                  />
                ))}
              </div>
            ))}
            {chart.dataLabels ? chart.bubbleSeries.map((series) => (
              series.points.map((point) => (
                <ChartDataLabel
                  chart={chart}
                  color={series.style.fill.color}
                  inside={isGridPointDataLabelInsidePosition(chart.dataLabelOptions.position)}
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
