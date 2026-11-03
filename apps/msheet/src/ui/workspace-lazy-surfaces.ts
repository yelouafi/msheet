// Rarely used workspace surfaces, loaded together after the grid is usable (workspace-surfaces.ts). Only that registry
// imports this module, dynamically; scripts/check-build-budgets.mjs fails when a module only these surfaces use ships
// before the grid is usable.
export {WorkbookColorThemeDialog} from "./WorkbookColorThemeDialog";
export {WorkbookCreatePivotDialog} from "./WorkbookCreatePivotDialog";
export {WorkbookFillSeriesDialog} from "./WorkbookFillSeriesDialog";
export {WorkbookLibraryDialog} from "./WorkbookLibraryDialog";
export {WorkbookNoteDialog} from "./WorkbookNoteDialog";
export {WorkbookPasteSpecialDialog} from "./WorkbookPasteSpecialControls";
export {WorkbookPrintPreview} from "./WorkbookPrintPreview";
export {WorkbookProtectionDialog} from "./WorkbookProtectionDialog";
export {WorkbookRemoveDuplicatesDialog} from "./WorkbookRemoveDuplicatesDialog";
export {WorkbookSettingsDialog} from "./WorkbookSettingsDialog";
export {WorkbookTextToColumnsDialog} from "./WorkbookTextToColumnsDialog";
