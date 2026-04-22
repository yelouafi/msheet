import { cellKey } from "./core/cell-address";
import type { CellCoord, CellData, CellValue, Worksheet } from "./core/types";
import { ErrorType, SpreadsheetError } from "./core/errors";
import { findIntersectingMerges } from "./merge-model";
import {
  isArrayLikeValue,
  toArrayLikeResult,
  type FormulaResult,
} from "./formula/reference-value";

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

export function clearFormulaCellSpill(
  sheet: Worksheet | undefined,
  anchor: CellCoord,
): void {
  if (!sheet) return;

  const anchorKey = cellKey(anchor.row, anchor.col);
  const anchorCell = sheet.cells[anchorKey];
  if (anchorCell?.spill?.kind === "anchor") {
    const { width, height } = anchorCell.spill;
    for (let rowOffset = 0; rowOffset < height; rowOffset += 1) {
      for (let colOffset = 0; colOffset < width; colOffset += 1) {
        const row = anchor.row + rowOffset;
        const col = anchor.col + colOffset;
        if (row === anchor.row && col === anchor.col) continue;

        const key = cellKey(row, col);
        const cell = sheet.cells[key];
        if (
          cell?.spill?.kind !== "child"
          || cell.spill.anchor.row !== anchor.row
          || cell.spill.anchor.col !== anchor.col
        ) {
          continue;
        }

        if (cell.format) {
          sheet.cells[key] = {
            input: "",
            value: null,
            format: cell.format,
          };
        } else {
          delete sheet.cells[key];
        }
      }
    }

    const nextCell = { ...anchorCell };
    delete nextCell.spill;
    sheet.cells[anchorKey] = nextCell;
    return;
  }

  for (const [key, cell] of Object.entries(sheet.cells)) {
    if (
      cell.spill?.kind !== "child"
      || cell.spill.anchor.row !== anchor.row
      || cell.spill.anchor.col !== anchor.col
    ) {
      continue;
    }

    if (cell.format) {
      sheet.cells[key] = {
        input: "",
        value: null,
        format: cell.format,
      };
    } else {
      delete sheet.cells[key];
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
): CellValue {
  const anchorKey = cellKey(anchor.row, anchor.col);

  if (!isArrayLikeValue(result)) {
    sheet.cells[anchorKey] = {
      ...anchorCell,
      value: result,
    };
    return result;
  }

  const { width, height, values } = toArrayLikeResult(result);
  const anchorValue = values[0]?.[0] ?? null;

  if (width === 1 && height === 1) {
    sheet.cells[anchorKey] = {
      ...anchorCell,
      value: anchorValue,
    };
    return anchorValue;
  }

  const spillBounds = {
    topLeft: cloneCoord(anchor),
    bottomRight: {
      row: anchor.row + height - 1,
      col: anchor.col + width - 1,
    },
  };

  if (findIntersectingMerges(sheet, spillBounds).length > 0) {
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
      if (isBlockingCell(existing)) {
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
        values[rowOffset]?.[colOffset] ?? null,
      );
    }
  }

  return anchorValue;
}
