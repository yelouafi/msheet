import type {
  BorderLineStyle,
  CellCoord,
  NamedRange,
  SelectionState,
  SessionState,
  SpreadsheetTable,
  Worksheet,
} from "@msheet/session";
import type {
  KeyboardTarget,
  PointerMode,
  SpreadsheetRuntimeOptions,
  SpreadsheetRuntimeSnapshot,
  SpreadsheetSettings,
} from "./spreadsheet-runtime";
import type { DisplayLanguageSetting } from "../ui/display-language";

// Store interface — thin facade over the headless engine/session APIs.
export interface SpreadsheetStore {
  // Data
  runtimeId: number;
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  namedRanges: Record<string, NamedRange>;
  tables: Record<string, SpreadsheetTable>;
  activeSheetId: string;
  config: { rows: number; cols: number };
  locale: string;
  functionLanguage: SpreadsheetSettings["functionLanguage"];
  displayLanguage: DisplayLanguageSetting;
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  decimalSeparator: string;
  thousandsSeparator: string;
  currencySymbol: string;
  customColors: string[];

  // Selection
  selection: SelectionState;
  editingCell: CellCoord | null;
  editingSheetId: string | null;
  editValue: string;
  editCursorPos: number;

  // Formula click/arrow-to-insert state
  formulaRefAnchor: CellCoord | null;
  formulaRefCurrent: CellCoord | null;
  formulaRefSheetId: string | null;
  formulaRefInsertPos: number;
  formulaRefLength: number;

  // History
  undoStack: SessionState["undoStack"];
  redoStack: SessionState["redoStack"];

  // Clipboard
  clipboard: SessionState["clipboard"];
  clipboardMode: SessionState["clipboardMode"];
  clipboardOverlayVisible: SessionState["clipboardOverlayVisible"];
  nextBorderColor: string;
  nextBorderWidth: number;
  nextBorderLineStyle: BorderLineStyle;

  // Headless interaction state
  keyboardTarget: KeyboardTarget;
  pointerMode: PointerMode;
  editorSelectionStart: number;
  editorSelectionEnd: number;
  formulaReady: boolean;
  recentGoToTargets: string[];
}

export type SpreadsheetStoreSnapshot = SpreadsheetRuntimeSnapshot & Pick<SpreadsheetStore, "displayLanguage">;

export type SpreadsheetStoreRuntimeOptions = Partial<SpreadsheetRuntimeOptions> & {
  displayLanguage?: DisplayLanguageSetting;
};
