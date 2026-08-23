import {
  createBorderEdgeKey,
  getBorderContributionForOwner,
  getBorderEdgeOwnerForSide,
  getCellBorderEdgeRef,
  type BorderSide,
} from "@msheet/core/borders";
import { normalizeBounds } from "@msheet/core/bounds";
import { isError } from "@msheet/core/errors";
import { isNumericValue, numericToCanonicalString } from "@msheet/core/numeric";
import type { CellCoord, CellData, CellValue } from "@msheet/core/types";
import { cloneCellFormat } from "@msheet/core/cell-format";
import { extractFormulaRefs, getFormulaExpression } from "@msheet/formula-language";
import type { SpreadsheetEngineApi } from "../../spreadsheet-engine-api";

type SpreadsheetEngine = SpreadsheetEngineApi;

const BORDER_SIDES = ["top", "right", "bottom", "left"] as const satisfies readonly BorderSide[];

function clonePlain<T>(value: T): T {
  return structuredClone(value);
}

function snapshotTypedValue(value: CellValue): unknown {
  if (value === null) return { kind: "blank" };
  if (isNumericValue(value)) {
    return { kind: "number", value: numericToCanonicalString(value) };
  }
  if (isError(value)) {
    return { kind: "error", type: value.type, message: value.message ?? null };
  }
  return { kind: typeof value, value };
}

function snapshotFormulaReferences(input: string): unknown[] {
  const expression = getFormulaExpression(input);
  if (expression === null) return [];
  return extractFormulaRefs(expression).map((reference) => ({
    label: reference.label,
    sheet: reference.sheet ?? null,
    cells: reference.cells.map((cell) => ({ ...cell })),
  }));
}

function snapshotMerge(engine: SpreadsheetEngine, sheetId: string, coord: CellCoord): unknown {
  const info = engine.getMergeInfo(sheetId, coord);
  if (!info) return null;
  return {
    isAnchor: info.isAnchor,
    startOffset: {
      row: info.region.start.row - coord.row,
      col: info.region.start.col - coord.col,
    },
    endOffset: {
      row: info.region.end.row - coord.row,
      col: info.region.end.col - coord.col,
    },
  };
}

function snapshotSpill(cell: CellData | undefined, coord: CellCoord): unknown {
  if (!cell?.spill) return null;
  return cell.spill.kind === "anchor"
    ? { ...cell.spill }
    : {
        kind: "child",
        anchorOffset: {
          row: cell.spill.anchor.row - coord.row,
          col: cell.spill.anchor.col - coord.col,
        },
      };
}

/**
 * Coordinate-local snapshot of every workbook-owned semantic that can travel
 * with or apply to a cell during a range mutation. Rule ids/ranges are omitted:
 * membership at this coordinate plus rule semantics is the stable contract.
 */
export function snapshotCellBundle(
  engine: SpreadsheetEngine,
  sheetId: string,
  coord: CellCoord,
) {
  const sheet = engine.createDocumentSnapshot().sheets[sheetId];
  const cell = engine.createCellSnapshot(sheetId, coord.row, coord.col);
  const dataValidation = engine.getDataValidationRules(sheetId)
    .filter((rule) => rule.ranges.some((range) => {
      const bounds = normalizeBounds(range);
      return coord.row >= bounds.topLeft.row
        && coord.row <= bounds.bottomRight.row
        && coord.col >= bounds.topLeft.col
        && coord.col <= bounds.bottomRight.col;
    }))
    .map(({ id: _id, ranges: _ranges, ...semantics }) => clonePlain(semantics));
  const conditionalFormats = (sheet?.conditionalFormats ?? [])
    .filter((rule) => rule.ranges.some((range) => {
      const bounds = normalizeBounds(range);
      return coord.row >= bounds.topLeft.row
        && coord.row <= bounds.bottomRight.row
        && coord.col >= bounds.topLeft.col
        && coord.col <= bounds.bottomRight.col;
    }))
    .map(({ id: _id, ranges: _ranges, ...semantics }) => clonePlain(semantics));

  return {
    input: cell?.input ?? null,
    formulaReferences: cell ? snapshotFormulaReferences(cell.input) : [],
    typedValue: snapshotTypedValue(cell?.value ?? null),
    source: cell?.source ? clonePlain(cell.source) : null,
    format: cloneCellFormat(cell?.format) ?? null,
    borders: Object.fromEntries(BORDER_SIDES.map((side) => [
      side,
      (() => {
        if (!sheet) return null;
        const ref = getCellBorderEdgeRef(coord.row, coord.col, side);
        const contribution = getBorderContributionForOwner(
          sheet.borderEdges[createBorderEdgeKey(ref.axis, ref.line, ref.offset)],
          getBorderEdgeOwnerForSide(side),
        );
        return contribution ? clonePlain(contribution.style) : null;
      })(),
    ])),
    dataValidation,
    conditionalFormats,
    hyperlink: cell?.hyperlink ? clonePlain(cell.hyperlink) : null,
    note: cell?.note ? clonePlain(cell.note) : null,
    commentThread: cell?.commentThread ? clonePlain(cell.commentThread) : null,
    merge: snapshotMerge(engine, sheetId, coord),
    spill: snapshotSpill(cell, coord),
  };
}
