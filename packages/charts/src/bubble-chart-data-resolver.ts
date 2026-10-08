import type {
  CellCoord,
  ChartDataOptions,
  ChartDataSource,
  ChartRangeReference,
  ChartSeriesSpec,
  ChartSheetObjectSpec,
  ResolvedChartData,
  ResolvedChartLabel,
  ResolvedChartSeries,
} from "@msheet/core/types";
import {
  resolveChartCellLabel,
  resolveChartCellsIncludedIndexes,
  resolveChartRangeIncludedIndexes,
  resolveChartRangeLabels,
  resolveChartRangeValues,
  type ResolveRangeChartDataOptions,
} from "./chart-data-resolver";

export type BubbleChartAuthoringMode = "explicit" | "implicit";

export type BubbleChartRoleOrigin =
  | { kind: "range"; reference: ChartRangeReference }
  | { kind: "sourceSeries"; sourceIndex: number };

export type BubbleChartNameOrigin =
  | { kind: "cell"; reference: NonNullable<ChartSeriesSpec["nameSource"]> }
  | { kind: "fallback" }
  | { kind: "literal" }
  | {
      kind: "sourceLabel";
      reference?: NonNullable<ChartSeriesSpec["nameSource"]>;
      sourceIndex: number;
    };

export interface ResolvedBubbleRoleDefinition {
  cells: CellCoord[];
  origin: BubbleChartRoleOrigin;
  /** Direct edit reference when source-series cells form one range. */
  reference?: ChartRangeReference;
  values: Array<number | null>;
}

export interface ResolvedBubbleSeriesDefinition {
  label?: ResolvedChartLabel;
  name: string;
  nameOrigin: BubbleChartNameOrigin;
  presentation: Pick<
    ChartSeriesSpec,
    "axisGroup" | "chartType" | "color" | "style"
  >;
  roles: {
    size?: ResolvedBubbleRoleDefinition;
    x?: ResolvedBubbleRoleDefinition;
    y?: ResolvedBubbleRoleDefinition;
  };
  sourceIndex?: number;
  specIndex: number;
}

export interface ResolvedBubbleCategoryDefinition {
  labels: ResolvedChartLabel[];
  origin: "categorySource" | "ordinal" | "source";
  reference?: ChartRangeReference;
}

export interface ResolvedBubbleChartDefinition {
  /** Series indexes available from the unfiltered configured chart source. */
  configuredSourceIndexes: number[];
  categories: ResolvedBubbleCategoryDefinition;
  mode: BubbleChartAuthoringMode;
  provenance?: ChartDataSource;
  series: ResolvedBubbleSeriesDefinition[];
}

export interface ResolvedBubbleChart {
  durable: ResolvedBubbleChartDefinition;
  visible: ResolvedChartData | null;
}

interface ResolvedImplicitBubbleDefinition {
  categories?: ResolvedBubbleCategoryDefinition;
  series: ResolvedBubbleSeriesDefinition;
}

export interface BubbleChartResolverHost {
  createRangeOptions(
    sheetId: string,
    dataOptions: ChartDataOptions | undefined,
  ): ResolveRangeChartDataOptions | null;
  resolveSourceData(
    source: ChartDataSource,
    dataOptions: ChartDataOptions | undefined,
  ): ResolvedChartData | null;
  resolveSourceSheetId(source: ChartDataSource): string | undefined;
}

const UNFILTERED_DATA_OPTIONS: ChartDataOptions = {
  includeFilteredRows: true,
  includeHiddenColumns: true,
  includeHiddenRows: true,
};

/**
 * Canonical Bubble chart resolution pipeline. Durable role definitions are
 * resolved from unfiltered authoring references first; visibility is a
 * separate logical-index projection over those definitions.
 */
export function resolveBubbleChart(
  chart: ChartSheetObjectSpec,
  dataOptions: ChartDataOptions | undefined,
  host: BubbleChartResolverHost,
): ResolvedBubbleChart | null {
  if (chart.type !== "bubble" || chart.pivotChart) return null;

  const configuredSource = chart.source;
  const implicitCandidate = isImplicitBubbleCandidate(chart);
  // The durable definition exposes all configured source indexes so session
  // commands never need to rederive the source shape. Explicit role series do
  // not otherwise depend on this source resolving successfully.
  const sourceData = configuredSource
    ? host.resolveSourceData(configuredSource, {
        ...dataOptions,
        ...UNFILTERED_DATA_OPTIONS,
      })
    : null;

  const implicit = implicitCandidate
    ? createImplicitSeriesDefinition(chart, sourceData, dataOptions, host)
    : null;
  const mode: BubbleChartAuthoringMode = implicit ? "implicit" : "explicit";
  const series = implicit
    ? [implicit.series]
    : implicitCandidate
      ? (sourceData?.series ?? []).map((_, sourceIndex) => (
          createExplicitSeriesDefinition(
            chart,
            { sourceIndex },
            sourceIndex,
            sourceData,
            dataOptions,
            host,
          )
        ))
      : (chart.series ?? []).map((spec, specIndex) => (
          createExplicitSeriesDefinition(
            chart,
            spec,
            specIndex,
            sourceData,
            dataOptions,
            host,
          )
        ));

  const categories = createDurableCategories(
    chart,
    mode,
    series,
    sourceData,
    dataOptions,
    host,
    implicit?.categories,
  );
  const provenance = configuredSource ?? deriveCompatibilityProvenance(series);
  const durable: ResolvedBubbleChartDefinition = {
    categories,
    configuredSourceIndexes: (sourceData?.series ?? []).map((_, index) => index),
    mode,
    ...(provenance ? { provenance } : {}),
    series,
  };

  return {
    durable,
    visible: provenance
      ? projectVisibleBubbleChart(
          durable,
          sourceData,
          dataOptions,
          host,
        )
      : null,
  };
}

function isImplicitBubbleCandidate(chart: ChartSheetObjectSpec): boolean {
  if (chart.source?.kind !== "range") return false;
  if (!chart.series) return true;
  return chart.series.length === 3 && chart.series.every((item, index) => (
    item.sourceIndex === index
    && !item.valuesSource
    && !item.xValuesSource
    && !item.bubbleSizeSource
  ));
}

function createImplicitSeriesDefinition(
  chart: ChartSheetObjectSpec,
  sourceData: ResolvedChartData | null,
  dataOptions: ChartDataOptions | undefined,
  host: BubbleChartResolverHost,
): ResolvedImplicitBubbleDefinition | null {
  if (
    !sourceData
    || sourceData.source.kind !== "range"
    || sourceData.mapping?.orientation !== sourceData.source.orientation
  ) {
    return null;
  }
  // A headerless labelled layout can look like a conventional header/category
  // mapping to the generic resolver. Classify that exact supported shape from
  // the unfiltered source first so its first point is not consumed as headers.
  const direct = createDirectImplicitSeriesDefinition(
    chart,
    sourceData.source,
    dataOptions,
    host,
  );
  if (direct?.categories) return direct;

  const mapped = createMappedImplicitSeriesDefinition(
    chart,
    sourceData,
    dataOptions,
    host,
  );
  return mapped ? { series: mapped } : direct;
}

function createMappedImplicitSeriesDefinition(
  chart: ChartSheetObjectSpec,
  sourceData: ResolvedChartData,
  dataOptions: ChartDataOptions | undefined,
  host: BubbleChartResolverHost,
): ResolvedBubbleSeriesDefinition | null {
  if (sourceData.source.kind !== "range" || sourceData.series.length !== 3) {
    return null;
  }
  const [xSource, ySource, sizeSource] = sourceData.series;
  if (
    !xSource
    || !ySource
    || !sizeSource
    || !areAlignedRoleCells(
      [xSource.valueCells, ySource.valueCells, sizeSource.valueCells],
      sourceData.source.orientation,
    )
  ) {
    return null;
  }
  const xReference = createRangeReferenceFromCells(
    xSource.valueCells,
    sourceData.source.sheetId,
  );
  const yReference = createRangeReferenceFromCells(
    ySource.valueCells,
    sourceData.source.sheetId,
  );
  const sizeReference = createRangeReferenceFromCells(
    sizeSource.valueCells,
    sourceData.source.sheetId,
  );
  if (!xReference || !yReference || !sizeReference) return null;

  const presentationSpec = chart.series?.[1];
  const nameSourceLabel = presentationSpec?.nameSource
    ? resolveNameSourceLabel(presentationSpec, 1, dataOptions, host)
    : undefined;
  const label = nameSourceLabel ?? ySource.label;
  return {
    ...(label ? { label: cloneLabel(label) } : {}),
    name: presentationSpec?.name ?? nameSourceLabel?.text ?? ySource.name,
    nameOrigin: presentationSpec?.name
      ? { kind: "literal" }
      : presentationSpec?.nameSource
        ? { kind: "cell", reference: cloneCellReference(presentationSpec.nameSource) }
        : createSourceLabelNameOrigin(
            1,
            ySource.label,
            sourceData.source.sheetId,
          ),
    presentation: createPresentation(chart, presentationSpec, 1),
    roles: {
      size: createSourceRangeRole(sizeReference, sizeSource),
      x: createSourceRangeRole(xReference, xSource),
      y: createSourceRangeRole(yReference, ySource),
    },
    sourceIndex: 1,
    specIndex: 1,
  };
}

function createDirectImplicitSeriesDefinition(
  chart: ChartSheetObjectSpec,
  source: Extract<ChartDataSource, { kind: "range" }>,
  dataOptions: ChartDataOptions | undefined,
  host: BubbleChartResolverHost,
): ResolvedImplicitBubbleDefinition | null {
  const { start, end } = source.range;
  const varyingStart = source.orientation === "columns" ? start.row : start.col;
  const varyingEnd = source.orientation === "columns" ? end.row : end.col;
  const fixedStart = source.orientation === "columns" ? start.col : start.row;
  const fixedEnd = source.orientation === "columns" ? end.col : end.row;
  const fixedCount = fixedEnd - fixedStart + 1;
  if ((fixedCount !== 3 && fixedCount !== 4) || varyingEnd < varyingStart) {
    return null;
  }

  const fullReferences = Array.from({ length: fixedCount }, (_, index): ChartRangeReference => ({
    sheetId: source.sheetId,
    range: source.orientation === "columns"
      ? {
          start: { row: varyingStart, col: fixedStart + index },
          end: { row: varyingEnd, col: fixedStart + index },
        }
      : {
          start: { row: fixedStart + index, col: varyingStart },
          end: { row: fixedStart + index, col: varyingEnd },
        },
  }));
  const fullRoles = fullReferences.map((reference) => (
    createRangeRole(reference, dataOptions, host)
  ));
  const hasLabelBand = fixedCount === 4;
  const roleOffset = hasLabelBand ? 1 : 0;
  // An ordinary header row has text/blank values in all three role positions.
  // One or two invalid first-role values are still a headerless logical point
  // and must not shift every durable range forward.
  if (
    hasLabelBand
    && fullRoles.slice(roleOffset).every((role) => role.values[0] === null)
  ) {
    return null;
  }
  const firstLabels = fullReferences.map((reference, index) => {
    const firstCell = reference.range.start;
    const options = host.createRangeOptions(reference.sheetId, {
      ...dataOptions,
      ...UNFILTERED_DATA_OPTIONS,
    });
    return options
      ? resolveChartCellLabel(
          { cell: firstCell, sheetId: reference.sheetId },
          `Series ${index + 1}`,
          options,
        )
      : undefined;
  });
  const hasHeader = !hasLabelBand
    && fullRoles.every((role) => role.values[0] === null)
    && firstLabels.every((label) => label?.kind === "cell");
  if (hasHeader && varyingStart === varyingEnd) return null;

  const references = hasHeader
    ? fullReferences.map((reference) => ({
        sheetId: reference.sheetId,
        range: source.orientation === "columns"
          ? {
              start: { row: reference.range.start.row + 1, col: reference.range.start.col },
              end: { ...reference.range.end },
            }
          : {
              start: { row: reference.range.start.row, col: reference.range.start.col + 1 },
              end: { ...reference.range.end },
            },
      }))
    : fullReferences;
  const roles = hasHeader
    ? references.map((reference) => createRangeRole(reference, dataOptions, host))
    : fullRoles;
  const valueRoles = roles.slice(roleOffset);
  if (valueRoles.some((role) => !role.values.some((value) => value !== null))) {
    return null;
  }

  const presentationSpec = chart.series?.[1];
  const nameSourceLabel = presentationSpec?.nameSource
    ? resolveNameSourceLabel(presentationSpec, 1, dataOptions, host)
    : undefined;
  const sourceLabel = hasHeader ? firstLabels[1] : undefined;
  const label = nameSourceLabel ?? sourceLabel;
  const series: ResolvedBubbleSeriesDefinition = {
    ...(label ? { label: cloneLabel(label) } : {}),
    name: presentationSpec?.name
      ?? nameSourceLabel?.text
      ?? sourceLabel?.text
      ?? "Series 1",
    nameOrigin: presentationSpec?.name
      ? { kind: "literal" }
      : presentationSpec?.nameSource
        ? { kind: "cell", reference: cloneCellReference(presentationSpec.nameSource) }
        : sourceLabel
          ? createSourceLabelNameOrigin(1, sourceLabel, source.sheetId)
          : { kind: "fallback" },
    presentation: createPresentation(chart, presentationSpec, 1),
    roles: {
      x: valueRoles[0],
      y: valueRoles[1],
      size: valueRoles[2],
    },
    sourceIndex: 1,
    specIndex: 1,
  };
  if (!hasLabelBand) return { series };

  const labelReference = fullReferences[0]!;
  const labelOptions = host.createRangeOptions(labelReference.sheetId, {
    ...dataOptions,
    ...UNFILTERED_DATA_OPTIONS,
  });
  const labels = labelOptions
    ? resolveChartRangeLabels(labelReference, labelOptions) ?? []
    : [];
  return {
    categories: {
      labels: createCategoryLabels(getDurablePointCount([series]), labels),
      origin: "source",
      reference: cloneRangeReference(labelReference),
    },
    series,
  };
}

function createExplicitSeriesDefinition(
  chart: ChartSheetObjectSpec,
  spec: ChartSeriesSpec,
  specIndex: number,
  sourceData: ResolvedChartData | null,
  dataOptions: ChartDataOptions | undefined,
  host: BubbleChartResolverHost,
): ResolvedBubbleSeriesDefinition {
  const sourceMetadataSeries = spec.sourceIndex !== undefined
    ? sourceData?.series[spec.sourceIndex]
    : undefined;
  const ySourceSeries = !spec.valuesSource ? sourceMetadataSeries : undefined;
  const y = spec.valuesSource
    ? createRangeRole(spec.valuesSource, dataOptions, host)
    : spec.sourceIndex !== undefined
      ? createSourceSeriesRole(
          spec.sourceIndex,
          ySourceSeries,
          chart.source && host.resolveSourceSheetId(chart.source),
        )
      : undefined;
  const x = spec.xValuesSource
    ? createRangeRole(spec.xValuesSource, dataOptions, host)
    : undefined;
  const size = spec.bubbleSizeSource
    ? createRangeRole(spec.bubbleSizeSource, dataOptions, host)
    : undefined;
  const sourceLabel = sourceMetadataSeries?.label;
  const nameSourceLabel = spec.nameSource
    ? resolveNameSourceLabel(spec, specIndex, dataOptions, host)
    : undefined;
  const label = nameSourceLabel ?? sourceLabel;
  const name = spec.name
    ?? nameSourceLabel?.text
    ?? sourceLabel?.text
    ?? sourceMetadataSeries?.name
    ?? `Series ${specIndex + 1}`;
  const nameOrigin: BubbleChartNameOrigin = spec.name
    ? { kind: "literal" }
    : spec.nameSource
      ? { kind: "cell", reference: cloneCellReference(spec.nameSource) }
      : sourceMetadataSeries
        ? createSourceLabelNameOrigin(
            spec.sourceIndex!,
            sourceLabel,
            chart.source && host.resolveSourceSheetId(chart.source),
          )
        : { kind: "fallback" };

  return {
    ...(label ? { label: cloneLabel(label) } : {}),
    name,
    nameOrigin,
    presentation: createPresentation(chart, spec, specIndex),
    roles: {
      ...(size ? { size } : {}),
      ...(x ? { x } : {}),
      ...(y ? { y } : {}),
    },
    ...(spec.sourceIndex !== undefined ? { sourceIndex: spec.sourceIndex } : {}),
    specIndex,
  };
}

function createRangeRole(
  reference: ChartRangeReference,
  dataOptions: ChartDataOptions | undefined,
  host: BubbleChartResolverHost,
): ResolvedBubbleRoleDefinition {
  const clonedReference = cloneRangeReference(reference);
  const options = host.createRangeOptions(reference.sheetId, {
    ...dataOptions,
    ...UNFILTERED_DATA_OPTIONS,
  });
  const resolved = options ? resolveChartRangeValues(reference, options) : null;
  return {
    cells: resolved?.valueCells?.map(cloneCell) ?? [],
    origin: { kind: "range", reference: clonedReference },
    values: resolved ? [...resolved.values] : [],
  };
}

function createSourceRangeRole(
  reference: ChartRangeReference,
  source: ResolvedChartSeries,
): ResolvedBubbleRoleDefinition {
  return {
    cells: source.valueCells?.map(cloneCell) ?? [],
    origin: { kind: "range", reference: cloneRangeReference(reference) },
    values: [...source.values],
  };
}

function createSourceSeriesRole(
  sourceIndex: number,
  source: ResolvedChartSeries | undefined,
  sourceSheetId: string | undefined,
): ResolvedBubbleRoleDefinition {
  const cells = source?.valueCells?.map(cloneCell) ?? [];
  const reference = sourceSheetId
    ? createRangeReferenceFromCells(cells, sourceSheetId)
    : null;
  return {
    cells,
    origin: { kind: "sourceSeries", sourceIndex },
    ...(reference ? { reference } : {}),
    values: source ? [...source.values] : [],
  };
}

function resolveNameSourceLabel(
  spec: ChartSeriesSpec,
  specIndex: number,
  dataOptions: ChartDataOptions | undefined,
  host: BubbleChartResolverHost,
): ResolvedChartLabel | undefined {
  const reference = spec.nameSource;
  if (!reference) return undefined;
  const options = host.createRangeOptions(reference.sheetId, {
    ...dataOptions,
    ...UNFILTERED_DATA_OPTIONS,
  });
  return options
    ? resolveChartCellLabel(reference, `Series ${specIndex + 1}`, options)
    : undefined;
}

function createSourceLabelNameOrigin(
  sourceIndex: number,
  label: ResolvedChartLabel | undefined,
  sheetId: string | undefined,
): BubbleChartNameOrigin {
  return {
    kind: "sourceLabel",
    ...(label?.cell && sheetId
      ? {
          reference: {
            cell: cloneCell(label.cell),
            sheetId,
          },
        }
      : {}),
    sourceIndex,
  };
}

function createDurableCategories(
  chart: ChartSheetObjectSpec,
  mode: BubbleChartAuthoringMode,
  series: readonly ResolvedBubbleSeriesDefinition[],
  sourceData: ResolvedChartData | null,
  dataOptions: ChartDataOptions | undefined,
  host: BubbleChartResolverHost,
  inferredCategories?: ResolvedBubbleCategoryDefinition,
): ResolvedBubbleCategoryDefinition {
  const pointCount = getDurablePointCount(series);
  if (chart.categorySource) {
    const options = host.createRangeOptions(chart.categorySource.sheetId, {
      ...dataOptions,
      ...UNFILTERED_DATA_OPTIONS,
    });
    const resolved = options
      ? resolveChartRangeLabels(chart.categorySource, options)
      : null;
    return {
      labels: createCategoryLabels(pointCount, resolved ?? []),
      origin: "categorySource",
      reference: cloneRangeReference(chart.categorySource),
    };
  }
  if (mode === "implicit" && inferredCategories) {
    return inferredCategories;
  }
  if (mode === "implicit") {
    const labels = sourceData?.categoryLabels ?? [];
    const xCells = new Set(series[0]?.roles.x?.cells.map(cellKey) ?? []);
    if (labels.some((label) => label.cell && xCells.has(cellKey(label.cell)))) {
      return {
        labels: createCategoryLabels(pointCount, []),
        origin: "ordinal",
      };
    }
    return {
      labels: createCategoryLabels(pointCount, labels),
      origin: "source",
      ...(sourceData?.source.kind === "range"
        ? createCategoryReference(labels, sourceData.source.sheetId)
        : {}),
    };
  }
  if (series.some((item) => item.sourceIndex !== undefined) && sourceData) {
    const labels = sourceData.categoryLabels ?? [];
    return {
      labels: createCategoryLabels(pointCount, labels),
      origin: "source",
      ...(sourceData.source.kind === "range"
        ? createCategoryReference(labels, sourceData.source.sheetId)
        : {}),
    };
  }
  return {
    labels: createCategoryLabels(pointCount, []),
    origin: "ordinal",
  };
}

function cellKey(cell: CellCoord): string {
  return `${cell.row}:${cell.col}`;
}

function createCategoryReference(
  labels: readonly ResolvedChartLabel[],
  sheetId: string,
): { reference?: ChartRangeReference } {
  const cells = labels.flatMap((label) => label.cell ? [label.cell] : []);
  if (cells.length !== labels.length) return {};
  const reference = createRangeReferenceFromCells(cells, sheetId);
  return reference ? { reference } : {};
}

function projectVisibleBubbleChart(
  durable: ResolvedBubbleChartDefinition,
  sourceData: ResolvedChartData | null,
  dataOptions: ChartDataOptions | undefined,
  host: BubbleChartResolverHost,
): ResolvedChartData {
  const categoryIndexes = getCategoryVisibilityIndexes(
    durable.categories,
    dataOptions,
    host,
  );
  const projections = durable.series.map((definition) => {
    const includedIndexes = getSeriesVisibilityIndexes(
      definition,
      categoryIndexes,
      dataOptions,
      host,
    );
    return {
      definition,
      includedIndexes,
      series: projectVisibleSeries(definition, includedIndexes),
    };
  });
  const visibleSeries = projections.flatMap((projection) => (
    projection.includedIndexes.length > 0 ? [projection.series] : []
  ));
  const visibleCategoryIndexes = durable.mode === "implicit"
    || durable.series.length === 1
    ? projections[0]?.includedIndexes ?? []
    : categoryIndexes;
  const categoryLabels = visibleCategoryIndexes.flatMap((index) => (
    durable.categories.labels[index]
      ? [cloneLabel(durable.categories.labels[index]!)]
      : []
  ));
  const mapping = sourceData?.mapping
    ? {
        ...sourceData.mapping,
        categoryLabels,
        bubbleSizeCells: visibleSeries.map((item) => item.bubbleSizeCells ?? []),
        seriesLabels: visibleSeries.flatMap((item) => (
          item.label ? [cloneLabel(item.label)] : []
        )),
        valueCells: visibleSeries.map((item) => item.valueCells ?? []),
        xValueCells: visibleSeries.map((item) => item.xValueCells ?? []),
      }
    : undefined;

  return {
    categories: categoryLabels.map((label) => label.text),
    categoryIndexes: [...visibleCategoryIndexes],
    categoryLabels,
    ...(mapping ? { mapping } : {}),
    source: durable.provenance!,
    series: visibleSeries,
  };
}

function getCategoryVisibilityIndexes(
  categories: ResolvedBubbleCategoryDefinition,
  dataOptions: ChartDataOptions | undefined,
  host: BubbleChartResolverHost,
): number[] {
  if (categories.origin !== "categorySource" || !categories.reference) {
    return categories.labels.map((_, index) => index);
  }
  const options = host.createRangeOptions(categories.reference.sheetId, dataOptions);
  if (!options) return [];
  const rangeIndexes = resolveChartRangeIncludedIndexes(categories.reference, options);
  if (!rangeIndexes) return [];
  const rangeLength = getRangeLogicalLength(categories.reference);
  const included = new Set(rangeIndexes);
  return categories.labels.flatMap((_, index) => (
    index >= rangeLength || included.has(index) ? [index] : []
  ));
}

function getSeriesVisibilityIndexes(
  definition: ResolvedBubbleSeriesDefinition,
  categoryIndexes: readonly number[],
  dataOptions: ChartDataOptions | undefined,
  host: BubbleChartResolverHost,
): number[] {
  let included: number[] | undefined = [...categoryIndexes];
  for (const role of [definition.roles.x, definition.roles.y, definition.roles.size]) {
    if (!role) continue;
    const roleIndexes = getRoleVisibilityIndexes(role, dataOptions, host);
    included = intersectIndexes(included, roleIndexes);
  }
  return included ?? [];
}

function getRoleVisibilityIndexes(
  role: ResolvedBubbleRoleDefinition,
  dataOptions: ChartDataOptions | undefined,
  host: BubbleChartResolverHost,
): number[] {
  if (role.origin.kind === "range") {
    const options = host.createRangeOptions(role.origin.reference.sheetId, dataOptions);
    return options
      ? resolveChartRangeIncludedIndexes(role.origin.reference, options) ?? []
      : [];
  }
  const sourceSheetId = role.reference?.sheetId;
  if (!sourceSheetId || role.cells.length === 0) return [];
  const options = host.createRangeOptions(sourceSheetId, dataOptions);
  return options ? resolveChartCellsIncludedIndexes(role.cells, options) : [];
}

function projectVisibleSeries(
  definition: ResolvedBubbleSeriesDefinition,
  includedIndexes: readonly number[],
): ResolvedChartSeries {
  const y = projectRole(definition.roles.y, includedIndexes);
  const x = projectRole(definition.roles.x, includedIndexes);
  const size = projectRole(definition.roles.size, includedIndexes);
  return {
    ...(definition.presentation.axisGroup
      ? { axisGroup: definition.presentation.axisGroup }
      : {}),
    ...(size
      ? { bubbleSizeCells: size.cells, bubbleSizes: size.values }
      : {}),
    ...(definition.label ? { label: cloneLabel(definition.label) } : {}),
    name: definition.name,
    pointIndexes: [...includedIndexes],
    presentationIndex: definition.specIndex,
    ...(definition.presentation.chartType
      ? { chartType: definition.presentation.chartType }
      : {}),
    ...(definition.presentation.color
      ? { color: definition.presentation.color }
      : {}),
    ...(definition.sourceIndex !== undefined
      ? { sourceIndex: definition.sourceIndex }
      : {}),
    valueCells: y?.cells ?? [],
    values: y?.values ?? [],
    ...(x ? { xValueCells: x.cells, xValues: x.values } : {}),
  };
}

function projectRole(
  role: ResolvedBubbleRoleDefinition | undefined,
  includedIndexes: readonly number[],
): { cells: CellCoord[]; values: Array<number | null> } | undefined {
  if (!role) return undefined;
  return {
    cells: includedIndexes.flatMap((index) => (
      role.cells[index] ? [cloneCell(role.cells[index]!)] : []
    )),
    values: includedIndexes.flatMap((index) => (
      index < role.values.length ? [role.values[index]!] : []
    )),
  };
}

function createPresentation(
  chart: ChartSheetObjectSpec,
  spec: ChartSeriesSpec | undefined,
  seriesIndex: number,
): ResolvedBubbleSeriesDefinition["presentation"] {
  const legacyStyle = !spec ? chart.seriesStyles?.[seriesIndex] : undefined;
  const color = spec?.color
    ?? spec?.style?.color
    ?? spec?.style?.fill?.color
    ?? spec?.style?.line?.color
    ?? legacyStyle?.color
    ?? legacyStyle?.fill?.color
    ?? legacyStyle?.line?.color;
  return {
    ...(spec?.axisGroup ? { axisGroup: spec.axisGroup } : {}),
    ...(spec?.chartType ? { chartType: spec.chartType } : {}),
    ...(color ? { color } : {}),
    ...(spec?.style ? { style: spec.style } : {}),
  };
}

function deriveCompatibilityProvenance(
  series: readonly ResolvedBubbleSeriesDefinition[],
): ChartDataSource | undefined {
  const yRange = series.find((item) => item.roles.y?.origin.kind === "range")
    ?.roles.y;
  if (!yRange || yRange.origin.kind !== "range") return undefined;
  const reference = yRange.origin.reference;
  return {
    kind: "range",
    orientation: reference.range.start.row === reference.range.end.row
      && reference.range.start.col !== reference.range.end.col
      ? "rows"
      : "columns",
    range: {
      start: cloneCell(reference.range.start),
      end: cloneCell(reference.range.end),
    },
    sheetId: reference.sheetId,
  };
}

function getDurablePointCount(
  series: readonly ResolvedBubbleSeriesDefinition[],
): number {
  return series.reduce((max, item) => Math.max(
    max,
    item.roles.x?.values.length ?? 0,
    item.roles.y?.values.length ?? 0,
    item.roles.size?.values.length ?? 0,
  ), 0);
}

function createCategoryLabels(
  count: number,
  labels: readonly ResolvedChartLabel[],
): ResolvedChartLabel[] {
  return Array.from({ length: count }, (_, index) => (
    labels[index] ? cloneLabel(labels[index]!) : createOrdinalLabel(index)
  ));
}

function createOrdinalLabel(index: number): ResolvedChartLabel {
  const text = `${index + 1}`;
  return { fallback: text, kind: "fallback", text };
}

function intersectIndexes(
  current: readonly number[] | undefined,
  next: readonly number[],
): number[] {
  if (!current) return [...next];
  const nextSet = new Set(next);
  return current.filter((index) => nextSet.has(index));
}

function areAlignedRoleCells(
  seriesCells: readonly (readonly CellCoord[] | undefined)[],
  orientation: "columns" | "rows",
): boolean {
  const [first, ...rest] = seriesCells;
  if (!first || first.length === 0 || rest.some((cells) => cells?.length !== first.length)) {
    return false;
  }
  return seriesCells.every((cells) => cells?.every((cell, index) => (
    orientation === "columns"
      ? cell.col === cells[0]?.col && cell.row === first[index]?.row
      : cell.row === cells[0]?.row && cell.col === first[index]?.col
  )) ?? false);
}

function createRangeReferenceFromCells(
  cells: readonly CellCoord[] | undefined,
  sheetId: string,
): ChartRangeReference | null {
  const first = cells?.[0];
  const last = cells?.[cells.length - 1];
  if (!first || !last) return null;
  const sameRow = cells.every((cell, index) => (
    cell.row === first.row && cell.col === first.col + index
  ));
  const sameColumn = cells.every((cell, index) => (
    cell.col === first.col && cell.row === first.row + index
  ));
  if (!sameRow && !sameColumn) return null;
  return {
    range: { start: cloneCell(first), end: cloneCell(last) },
    sheetId,
  };
}

function getRangeLogicalLength(reference: ChartRangeReference): number {
  return Math.max(
    Math.abs(reference.range.end.row - reference.range.start.row) + 1,
    Math.abs(reference.range.end.col - reference.range.start.col) + 1,
  );
}

function cloneRangeReference(reference: ChartRangeReference): ChartRangeReference {
  return {
    range: {
      start: cloneCell(reference.range.start),
      end: cloneCell(reference.range.end),
    },
    sheetId: reference.sheetId,
  };
}

function cloneCellReference(
  reference: NonNullable<ChartSeriesSpec["nameSource"]>,
): NonNullable<ChartSeriesSpec["nameSource"]> {
  return { cell: cloneCell(reference.cell), sheetId: reference.sheetId };
}

function cloneCell(cell: CellCoord): CellCoord {
  return { col: cell.col, row: cell.row };
}

function cloneLabel(label: ResolvedChartLabel): ResolvedChartLabel {
  return {
    ...label,
    ...(label.cell ? { cell: cloneCell(label.cell) } : {}),
  };
}
