import type { CellCoord } from "./core/types";
import type { SpreadsheetEngine } from "./SpreadsheetEngine";

/**
 * High-level user commands — framework-agnostic replacements for the
 * keyboard/mouse handlers in Grid.tsx + CellEditor.tsx + FormulaBar.tsx.
 *
 * Every method takes the engine + a minimal payload. No DOM events, no React.
 */

// -------------------------------------------------------------------------
// Navigation (Grid-level keyboard)
// -------------------------------------------------------------------------

export type Direction = "up" | "down" | "left" | "right";

const DELTAS: Record<Direction, [number, number]> = {
  up: [-1, 0],
  down: [1, 0],
  left: [0, -1],
  right: [0, 1],
};

/**
 * Arrow-key navigation.
 * - In normal mode: moves active cell (or extends selection with shift).
 * - In editing + formula-ref mode: delegates to moveFormulaRef.
 */
export function navigate(
  engine: SpreadsheetEngine,
  direction: Direction,
  shift: boolean = false,
): void {
  const s = engine.getState();
  const [dRow, dCol] = DELTAS[direction];

  // Editing + formula ref insert point → move/insert ref
  if (s.editingCell && engine.isFormulaMode() && engine.isAtRefInsertPoint()) {
    engine.moveFormulaRef(dRow, dCol, shift);
    return;
  }

  // Normal grid navigation
  if (!s.editingCell) {
    const { activeCell } = s.selection;
    const { rows, cols } = s.config;
    if (shift) {
      const lastRange = s.selection.ranges[s.selection.ranges.length - 1];
      const nr = Math.max(0, Math.min(rows - 1, lastRange.end.row + dRow));
      const nc = Math.max(0, Math.min(cols - 1, lastRange.end.col + dCol));
      engine.extendSelection({ row: nr, col: nc });
    } else {
      const nr = Math.max(0, Math.min(rows - 1, activeCell.row + dRow));
      const nc = Math.max(0, Math.min(cols - 1, activeCell.col + dCol));
      engine.setActiveCell({ row: nr, col: nc });
    }
  }
}

// -------------------------------------------------------------------------
// Tab navigation
// -------------------------------------------------------------------------

export function tab(engine: SpreadsheetEngine, shift: boolean = false): void {
  const s = engine.getState();
  const { cols } = s.config;

  if (s.editingCell) {
    engine.commitEdit();
  }

  const { activeCell } = engine.getState().selection;
  const nc = shift
    ? Math.max(0, activeCell.col - 1)
    : Math.min(cols - 1, activeCell.col + 1);
  engine.setActiveCell({ row: activeCell.row, col: nc });
}

// -------------------------------------------------------------------------
// Enter key
// -------------------------------------------------------------------------

export function enter(engine: SpreadsheetEngine, shift: boolean = false): void {
  const s = engine.getState();

  if (s.editingCell) {
    // Finish ref insertion if active
    if (s.formulaRefAnchor) {
      engine.finishFormulaRef();
    }
    engine.commitEdit();
    const { activeCell } = engine.getState().selection;
    if (shift) {
      engine.setActiveCell({ row: Math.max(0, activeCell.row - 1), col: activeCell.col });
    } else {
      engine.setActiveCell({ row: activeCell.row + 1, col: activeCell.col });
    }
  } else {
    if (shift) {
      const { activeCell } = s.selection;
      engine.setActiveCell({ row: Math.max(0, activeCell.row - 1), col: activeCell.col });
    } else {
      engine.startEditing();
    }
  }
}

// -------------------------------------------------------------------------
// Escape key
// -------------------------------------------------------------------------

export function escape(engine: SpreadsheetEngine): void {
  const s = engine.getState();
  if (s.editingCell) {
    engine.cancelEdit();
  } else {
    engine.dismissClipboardOverlay();
  }
}

// -------------------------------------------------------------------------
// F2 — edit current cell
// -------------------------------------------------------------------------

export function editCell(engine: SpreadsheetEngine): void {
  engine.startEditing();
}

// -------------------------------------------------------------------------
// Delete / Backspace
// -------------------------------------------------------------------------

export function deleteCells(engine: SpreadsheetEngine): void {
  const s = engine.getState();
  if (!s.editingCell) {
    engine.clearSelectedCells();
  }
}

// -------------------------------------------------------------------------
// Type a character (starts editing if not already)
// -------------------------------------------------------------------------

export function typeChar(engine: SpreadsheetEngine, char: string): void {
  const s = engine.getState();
  if (!s.editingCell) {
    engine.startEditing(char);
  }
}

// -------------------------------------------------------------------------
// Typing during edit — update the edit value & cursor
// -------------------------------------------------------------------------

export function setEditText(
  engine: SpreadsheetEngine,
  value: string,
  cursorPos?: number,
): void {
  const s = engine.getState();
  if (!s.editingCell) return;

  // If there's an active formula ref, finish it before accepting new text
  if (s.formulaRefAnchor) {
    engine.finishFormulaRef();
  }

  engine.setEditValue(value);
  if (cursorPos !== undefined) {
    engine.setEditCursorPos(cursorPos);
  } else {
    engine.setEditCursorPos(value.length);
  }
}

// -------------------------------------------------------------------------
// Mouse: click a cell
// -------------------------------------------------------------------------

export function clickCell(
  engine: SpreadsheetEngine,
  coord: CellCoord,
  shift: boolean = false,
): void {
  const s = engine.getState();

  // Formula mode: clicking inserts a cell reference
  if (engine.isFormulaMode()) {
    engine.insertFormulaRef(coord);
    return;
  }

  // If editing, commit first
  if (s.editingCell) {
    engine.commitEdit();
  }

  if (shift) {
    engine.extendSelection(coord);
  } else {
    engine.setActiveCell(coord);
  }
}

// -------------------------------------------------------------------------
// Mouse: drag to a cell (during mouse-down)
// -------------------------------------------------------------------------

export function dragTo(
  engine: SpreadsheetEngine,
  coord: CellCoord,
  formulaDragging: boolean,
): void {
  if (formulaDragging) {
    engine.extendFormulaRef(coord);
  } else {
    engine.extendSelection(coord);
  }
}

// -------------------------------------------------------------------------
// Mouse: drag the fill handle to a target cell
// -------------------------------------------------------------------------

export function autofillTo(
  engine: SpreadsheetEngine,
  coord: CellCoord,
): void {
  engine.autofillSelectionTo(coord);
}

// -------------------------------------------------------------------------
// Mouse: release
// -------------------------------------------------------------------------

export function releaseMouse(
  engine: SpreadsheetEngine,
  formulaDragging: boolean,
): void {
  if (formulaDragging) {
    engine.finishFormulaRef();
  }
}

// -------------------------------------------------------------------------
// Double-click: edit cell
// -------------------------------------------------------------------------

export function doubleClickCell(
  engine: SpreadsheetEngine,
  coord: CellCoord,
): void {
  engine.setActiveCell(coord);
  engine.startEditing();
}

// -------------------------------------------------------------------------
// Keyboard shortcuts (Ctrl/Cmd combos)
// -------------------------------------------------------------------------

export function shortcutUndo(engine: SpreadsheetEngine): void {
  engine.undo();
}

export function shortcutRedo(engine: SpreadsheetEngine): void {
  engine.redo();
}

export function shortcutCopy(engine: SpreadsheetEngine): void {
  engine.copy();
}

export function shortcutCut(engine: SpreadsheetEngine): void {
  engine.cut();
}

export function shortcutPaste(engine: SpreadsheetEngine): void {
  engine.paste();
}

export function shortcutBold(engine: SpreadsheetEngine): void {
  const s = engine.getState();
  const cell = engine.getCellData(
    s.activeSheetId,
    s.selection.activeCell.row,
    s.selection.activeCell.col,
  );
  engine.formatSelectedCells({ bold: !cell?.format?.bold });
}

export function shortcutItalic(engine: SpreadsheetEngine): void {
  const s = engine.getState();
  const cell = engine.getCellData(
    s.activeSheetId,
    s.selection.activeCell.row,
    s.selection.activeCell.col,
  );
  engine.formatSelectedCells({ italic: !cell?.format?.italic });
}
