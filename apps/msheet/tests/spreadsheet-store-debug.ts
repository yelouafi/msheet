import type {
  CellCoord,
  NamedRange,
  SheetObject,
  SelectionState,
  SessionState,
  SpreadsheetTable,
  Worksheet,
} from "@msheet/session";
import {
  engine,
  getSpreadsheetRuntime,
  interaction,
  isSpreadsheetRuntimeFormulaReady,
  session,
  type KeyboardTarget,
  type PointerMode,
  type SpreadsheetSettings,
} from "../src/store/spreadsheet-runtime";
import { getDisplayLanguage } from "../src/store/display-language-model";
import type { DisplayLanguageSetting } from "../src/ui/display-language";

export interface SpreadsheetStoreDebugSnapshot {
  runtimeId: number;
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  namedRanges: Record<string, NamedRange>;
  tables: Record<string, SpreadsheetTable>;
  sheetObjects: Record<string, SheetObject>;
  config: { rows: number; cols: number };
  locale: string;
  functionLanguage: SpreadsheetSettings["functionLanguage"];
  displayLanguage: DisplayLanguageSetting;
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: string;
  thousandsSeparator: string;
  currencySymbol: string;
  customColors: string[];
  activeSheetId: string;
  selection: SelectionState;
  editingCell: CellCoord | null;
  editingSheetId: string | null;
  editValue: string;
  editCursorPos: number;
  formulaRefAnchor: CellCoord | null;
  formulaRefCurrent: CellCoord | null;
  formulaRefSheetId: string | null;
  formulaRefInsertPos: number;
  formulaRefLength: number;
  undoStack: SessionState["undoStack"];
  redoStack: SessionState["redoStack"];
  clipboard: SessionState["clipboard"];
  clipboardMode: SessionState["clipboardMode"];
  clipboardOverlayVisible: SessionState["clipboardOverlayVisible"];
  nextBorderColor: string;
  nextBorderWidth: number;
  nextBorderLineStyle: SessionState["nextBorderLineStyle"];
  keyboardTarget: KeyboardTarget;
  pointerMode: PointerMode;
  editorSelectionStart: number;
  editorSelectionEnd: number;
  recentGoToTargets: string[];
  formulaReady: boolean;
}

// Debug/test bridge for assertions that still need the full runtime mirror.
export function getSpreadsheetStoreDebugSnapshot(): SpreadsheetStoreDebugSnapshot {
  const document = engine.createDocumentSnapshot();
  const runtime = session.getState();
  const interactionState = interaction.getState();
  const settings = engine.getSettings();
  return {
    runtimeId: getSpreadsheetRuntime().id,
    sheets: document.sheets,
    sheetOrder: document.sheetOrder,
    namedRanges: document.namedRanges,
    tables: document.tables,
    sheetObjects: document.sheetObjects ?? {},
    config: document.config,
    locale: engine.getLocale() ?? new Intl.DateTimeFormat().resolvedOptions().locale,
    functionLanguage: settings.functionLanguage,
    displayLanguage: getDisplayLanguage(),
    dateOrderPreference: settings.dateOrderPreference,
    decimalSeparator: settings.decimalSeparator,
    thousandsSeparator: settings.thousandsSeparator,
    currencySymbol: settings.currencySymbol,
    customColors: engine.getCustomColors(),
    activeSheetId: runtime.activeSheetId,
    selection: runtime.selection,
    editingCell: runtime.editingCell,
    editingSheetId: runtime.editingSheetId,
    editValue: runtime.editValue,
    editCursorPos: runtime.editCursorPos,
    formulaRefAnchor: runtime.formulaRefAnchor,
    formulaRefCurrent: runtime.formulaRefCurrent,
    formulaRefSheetId: runtime.formulaRefSheetId,
    formulaRefInsertPos: runtime.formulaRefInsertPos,
    formulaRefLength: runtime.formulaRefLength,
    undoStack: runtime.undoStack,
    redoStack: runtime.redoStack,
    clipboard: runtime.clipboard,
    clipboardMode: runtime.clipboardMode,
    clipboardOverlayVisible: runtime.clipboardOverlayVisible,
    nextBorderColor: runtime.nextBorderColor,
    nextBorderWidth: runtime.nextBorderWidth,
    nextBorderLineStyle: runtime.nextBorderLineStyle,
    keyboardTarget: interactionState.keyboardTarget,
    pointerMode: interactionState.pointerMode,
    editorSelectionStart: runtime.editorSelectionStart,
    editorSelectionEnd: runtime.editorSelectionEnd,
    recentGoToTargets: runtime.recentGoToTargets,
    formulaReady: isSpreadsheetRuntimeFormulaReady(),
  };
}
