import {
  doBoundsIntersect,
  normalizeBounds,
  type RectBounds,
} from "@msheet/core/bounds";
import { cellKey } from "@msheet/core/cell-address";
import { findIntersectingMerges } from "@msheet/core/merges";
import { getSpreadsheetTableBounds } from "@msheet/core/tables";
import type {
  CellCoord,
  CellData,
  Worksheet,
} from "@msheet/core/types";
import type { SpreadsheetDocumentState } from "../document-state";
import type {
  PivotBlockingRegion,
  PivotGeneratedRegion,
  PivotRefreshError,
  PivotSource,
  PivotSourceId,
  PivotTableId,
  PivotTableResultState,
} from "./index";

export interface PivotPlacementPreflightOptions {
  excludePivotTableIds?: ReadonlySet<PivotTableId>;
  proposedRegions?: readonly {
    pivotTableId: PivotTableId;
    region: PivotGeneratedRegion;
  }[];
  sourceOverride?: PivotSource;
}

export interface PivotPlacementPreflightInput {
  document: SpreadsheetDocumentState;
  resultStates: ReadonlyMap<PivotTableId, PivotTableResultState>;
  pivotTableId: PivotTableId | undefined;
  sourceId: PivotSourceId;
  region: PivotGeneratedRegion;
  options?: PivotPlacementPreflightOptions;
}

export function preflightPivotPlacement(
  input: PivotPlacementPreflightInput,
): PivotRefreshError | null {
  const {
    document,
    resultStates,
    pivotTableId,
    sourceId,
    region,
    options = {},
  } = input;
  const context = {
    ...(pivotTableId ? { pivotTableId } : {}),
    sourceId,
  };
  const sheet = document.sheets[region.sheetId];
  if (!sheet) {
    return {
      code: "missingDestinationSheet",
      message: `PivotTable destination sheet "${region.sheetId}" does not exist.`,
      ...context,
    };
  }
  if (
    !Number.isInteger(region.anchor.row)
    || !Number.isInteger(region.anchor.col)
    || region.anchor.row < 0
    || region.anchor.col < 0
  ) {
    return {
      code: "invalidDestination",
      message: "PivotTable destinations require a non-negative integer anchor.",
      ...context,
    };
  }

  const bounds = normalizeBounds(region.range);
  const sheetRows = sheet.gridRows ?? document.config.rows;
  const sheetCols = sheet.gridCols ?? document.config.cols;
  if (
    region.anchor.row >= sheetRows
    || region.anchor.col >= sheetCols
  ) {
    return {
      code: "destinationOutOfBounds",
      message: "The PivotTable anchor is outside the destination sheet grid.",
      ...context,
      blockingRegion: createPivotBlockingRegion(
        "cell",
        region.sheetId,
        bounds,
      ),
    };
  }

  const source = options.sourceOverride ?? document.pivotSources[sourceId];
  const sourceRegion = source ? getPivotSourceRegion(document, source) : null;
  if (
    sourceRegion
    && sourceRegion.sheetId === region.sheetId
    && doBoundsIntersect(bounds, sourceRegion.bounds)
  ) {
    return createPivotCollisionError(
      "The PivotTable result overlaps its source.",
      context,
      createPivotBlockingRegion(
        "source",
        sourceRegion.sheetId,
        sourceRegion.bounds,
        sourceRegion.objectId,
      ),
    );
  }

  const merge = findIntersectingMerges(sheet, bounds)[0];
  if (merge) {
    return createPivotCollisionError(
      "The PivotTable result overlaps merged cells.",
      context,
      createPivotBlockingRegion(
        "merge",
        region.sheetId,
        normalizeBounds(merge.region),
        merge.key,
      ),
    );
  }

  for (const table of Object.values(document.tables)) {
    if (table.sheetId !== region.sheetId) continue;
    const tableBounds = getSpreadsheetTableBounds(table);
    if (!doBoundsIntersect(bounds, tableBounds)) continue;
    return createPivotCollisionError(
      `The PivotTable result overlaps table "${table.name}".`,
      context,
      createPivotBlockingRegion(
        "table",
        region.sheetId,
        tableBounds,
        table.id,
      ),
    );
  }

  const excludedPivotTableIds = options.excludePivotTableIds ?? new Set();
  for (const [candidateId, candidateState] of resultStates) {
    if (
      candidateId === pivotTableId
      || excludedPivotTableIds.has(candidateId)
      || !candidateState.region
      || candidateState.region.sheetId !== region.sheetId
    ) {
      continue;
    }
    const candidateBounds = normalizeBounds(candidateState.region.range);
    if (!doBoundsIntersect(bounds, candidateBounds)) continue;
    return createPivotCollisionError(
      "The PivotTable result overlaps another PivotTable.",
      context,
      createPivotBlockingRegion(
        "pivotTable",
        region.sheetId,
        candidateBounds,
        candidateId,
      ),
    );
  }
  for (const candidate of options.proposedRegions ?? []) {
    if (
      candidate.pivotTableId === pivotTableId
      || candidate.region.sheetId !== region.sheetId
    ) {
      continue;
    }
    const candidateBounds = normalizeBounds(candidate.region.range);
    if (!doBoundsIntersect(bounds, candidateBounds)) continue;
    return createPivotCollisionError(
      "The PivotTable result overlaps another PivotTable.",
      context,
      createPivotBlockingRegion(
        "pivotTable",
        region.sheetId,
        candidateBounds,
        candidate.pivotTableId,
      ),
    );
  }

  for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
    for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
      const cell = sheet.cells[cellKey(row, col)];
      if (!cell) continue;
      if (cell.spill) {
        return createPivotCollisionError(
          "The PivotTable result overlaps a dynamic-array spill.",
          context,
          createPivotBlockingRegion(
            "spill",
            region.sheetId,
            getSpillBounds(sheet, { row, col }, cell),
          ),
        );
      }
      if (cell.input.trim() !== "" || cell.value !== null) {
        return createPivotCollisionError(
          "The PivotTable result overlaps an existing cell value.",
          context,
          createPivotBlockingRegion(
            "cell",
            region.sheetId,
            {
              topLeft: { row, col },
              bottomRight: { row, col },
            },
          ),
        );
      }
    }
  }

  return null;
}

export function isPivotPlacementError(error: PivotRefreshError): boolean {
  return (
    error.code === "missingDestinationSheet"
    || error.code === "invalidDestination"
    || error.code === "destinationOutOfBounds"
    || error.code === "collision"
  );
}

function getPivotSourceRegion(
  document: SpreadsheetDocumentState,
  source: PivotSource,
): { sheetId: string; bounds: RectBounds; objectId?: string } | null {
  if (source.kind === "range") {
    return {
      sheetId: source.sheetId,
      bounds: normalizeBounds(source.range),
      objectId: source.id,
    };
  }
  const table = document.tables[source.tableId];
  return table
    ? {
        sheetId: table.sheetId,
        bounds: getSpreadsheetTableBounds(table),
        objectId: table.id,
      }
    : null;
}

function getSpillBounds(
  sheet: Worksheet,
  coord: CellCoord,
  cell: CellData,
): RectBounds {
  const anchor = cell.spill?.kind === "child"
    ? cell.spill.anchor
    : coord;
  const anchorCell = sheet.cells[cellKey(anchor.row, anchor.col)];
  if (anchorCell?.spill?.kind !== "anchor") {
    return {
      topLeft: { ...coord },
      bottomRight: { ...coord },
    };
  }
  return {
    topLeft: { ...anchor },
    bottomRight: {
      row: anchor.row + anchorCell.spill.height - 1,
      col: anchor.col + anchorCell.spill.width - 1,
    },
  };
}

function createPivotBlockingRegion(
  kind: PivotBlockingRegion["kind"],
  sheetId: string,
  bounds: RectBounds,
  objectId?: string,
): PivotBlockingRegion {
  return {
    kind,
    sheetId,
    range: {
      start: { ...bounds.topLeft },
      end: { ...bounds.bottomRight },
    },
    ...(objectId ? { objectId } : {}),
  };
}

function createPivotCollisionError(
  message: string,
  context: {
    pivotTableId?: PivotTableId;
    sourceId: PivotSourceId;
  },
  blockingRegion: PivotBlockingRegion,
): PivotRefreshError {
  return {
    code: "collision",
    message,
    ...context,
    blockingRegion,
  };
}
