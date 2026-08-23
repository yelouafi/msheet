import { cellKey } from "@msheet/core/cell-address";
import type { RectBounds } from "@msheet/core/bounds";
import type { CellCoord, CellData, CellValue, Worksheet } from "@msheet/core/types";
import { ErrorType, SpreadsheetError } from "@msheet/core/errors";
import { findIntersectingMerges } from "@msheet/core/merges";
import {
  isArrayLikeValue,
  toArrayLikeResult,
  type FormulaResult,
} from "@msheet/formula/reference-value";
import { cloneValidatedCellValue } from "./pivot/value";

function cloneCoord(coord: CellCoord): CellCoord {
  return { row: coord.row, col: coord.col };
}

export function isSpillChildCell(cell: CellData | undefined): boolean {
  return cell?.spill?.kind === "child";
}

export function isSpillAnchorCell(cell: CellData | undefined): boolean {
  return cell?.spill?.kind === "anchor";
}

export function resolveSpillAnchor(sheet: Worksheet | undefined, coord: CellCoord): CellCoord {
  const cell = sheet?.cells[cellKey(coord.row, coord.col)];
  if (cell?.spill?.kind === "child") {
    return cloneCoord(cell.spill.anchor);
  }
  return cloneCoord(coord);
}

export function clearSheetSpills(sheet: Worksheet | undefined): void {
  if (!sheet) return;

  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (cell.spill?.kind === "child") {
      if (cell.format) {
        sheet.cells[key] = {
          input: "",
          value: null,
          format: cell.format,
        };
      } else {
        delete sheet.cells[key];
      }
      continue;
    }

    if (cell.spill?.kind === "anchor") {
      const nextCell = { ...cell };
      delete nextCell.spill;
      sheet.cells[key] = nextCell;
    }
  }
}

export function getSpillAliasSignature(
  sheets: Record<string, Worksheet>,
  sheetOrder: string[],
): string {
  const aliases: string[] = [];

  for (const sheetId of sheetOrder) {
    const sheet = sheets[sheetId];
    if (!sheet) continue;

    for (const [coord, cell] of Object.entries(sheet.cells)) {
      if (cell.spill?.kind !== "child") continue;
      aliases.push(`${sheetId}!${coord}->${sheetId}!${cellKey(cell.spill.anchor.row, cell.spill.anchor.col)}`);
    }
  }

  aliases.sort();
  return aliases.join("|");
}

function isBlockingCell(cell: CellData | undefined): boolean {
  if (!cell) return false;
  return cell.input.trim() !== "" || cell.value !== null;
}

function createSpillChildCell(
  existing: CellData | undefined,
  anchor: CellCoord,
  value: CellValue,
): CellData {
  const nextCell: CellData = existing?.format
    ? {
        input: "",
        value,
        format: existing.format,
      }
    : {
        input: "",
        value,
      };

  nextCell.spill = {
    kind: "child",
    anchor: cloneCoord(anchor),
  };
  return nextCell;
}

export function projectFormulaResult(
  sheet: Worksheet,
  anchor: CellCoord,
  anchorCell: CellData,
  result: FormulaResult,
  options: {
    isCellBlocked?: (row: number, col: number) => boolean;
    onSpillProjection?: (projection: {
      bounds: RectBounds | null;
      projected: boolean;
    }) => void;
  } = {},
): CellValue {
  const anchorKey = cellKey(anchor.row, anchor.col);

  if (!isArrayLikeValue(result)) {
    const ownedResult = cloneValidatedCellValue(result);
    options.onSpillProjection?.({ bounds: null, projected: false });
    sheet.cells[anchorKey] = {
      ...anchorCell,
      value: ownedResult,
    };
    return cloneValidatedCellValue(ownedResult);
  }

  const { width, height, values } = toArrayLikeResult(result);
  if (
    !Number.isSafeInteger(width)
    || !Number.isSafeInteger(height)
    || width < 1
    || height < 1
  ) {
    throw new TypeError("Formula implementation returned an invalid array shape.");
  }
  const ownedValues: CellValue[][] = [];
  for (let row = 0; row < height; row += 1) {
    const sourceRow = values[row];
    if (sourceRow !== undefined && !Array.isArray(sourceRow)) {
      throw new TypeError("Formula implementation returned an invalid array row.");
    }
    const ownedRow: CellValue[] = [];
    for (let col = 0; col < width; col += 1) {
      ownedRow.push(cloneValidatedCellValue(sourceRow?.[col] ?? null));
    }
    ownedValues.push(ownedRow);
  }
  const anchorValue = ownedValues[0]?.[0] ?? null;

  if (width === 1 && height === 1) {
    options.onSpillProjection?.({ bounds: null, projected: false });
    sheet.cells[anchorKey] = {
      ...anchorCell,
      value: anchorValue,
    };
    return cloneValidatedCellValue(anchorValue);
  }

  const spillBounds = {
    topLeft: cloneCoord(anchor),
    bottomRight: {
      row: anchor.row + height - 1,
      col: anchor.col + width - 1,
    },
  };

  if (findIntersectingMerges(sheet, spillBounds).length > 0) {
    options.onSpillProjection?.({ bounds: spillBounds, projected: false });
    const error = new SpreadsheetError(ErrorType.SPILL);
    sheet.cells[anchorKey] = {
      ...anchorCell,
      value: error,
    };
    return error;
  }

  for (let rowOffset = 0; rowOffset < height; rowOffset++) {
    for (let colOffset = 0; colOffset < width; colOffset++) {
      const row = anchor.row + rowOffset;
      const col = anchor.col + colOffset;
      if (row === anchor.row && col === anchor.col) continue;

      const existing = sheet.cells[cellKey(row, col)];
      if (options.isCellBlocked?.(row, col) || isBlockingCell(existing)) {
        options.onSpillProjection?.({ bounds: spillBounds, projected: false });
        const error = new SpreadsheetError(ErrorType.SPILL);
        sheet.cells[anchorKey] = {
          ...anchorCell,
          value: error,
        };
        return error;
      }
    }
  }

  sheet.cells[anchorKey] = {
    ...anchorCell,
    value: anchorValue,
    spill: {
      kind: "anchor",
      width,
      height,
    },
  };

  for (let rowOffset = 0; rowOffset < height; rowOffset++) {
    for (let colOffset = 0; colOffset < width; colOffset++) {
      const row = anchor.row + rowOffset;
      const col = anchor.col + colOffset;
      if (row === anchor.row && col === anchor.col) continue;

      const childKey = cellKey(row, col);
      sheet.cells[childKey] = createSpillChildCell(
        sheet.cells[childKey],
        anchor,
        ownedValues[rowOffset]?.[colOffset] ?? null,
      );
    }
  }

  options.onSpillProjection?.({ bounds: spillBounds, projected: true });

  return cloneValidatedCellValue(anchorValue);
}
