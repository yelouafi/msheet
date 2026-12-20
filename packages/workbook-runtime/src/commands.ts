import type {ColorTheme} from "@msheet/core/colors";
import type { DimensionWrite } from "./features/sheet-dimensions";
import type {WorkbookRowImportOptions} from "./features/row-import";
import type {WorkbookRangeCopySource} from "./range-copy-source";
import type { CellAnnotationWrite } from "./features/cell-annotations";
import type { WorksheetProtectionDefinition } from "./features/sheet-protection";
import type { CellRange, DataValidationRule, WorksheetPrintSettings } from "@msheet/core/types";
import type { ConditionalFormatDefinition } from "./features/conditional-format-definition";
import type { AxisVisibilityWrite, AxisVisibilityRange } from "./features/axis-visibility";
import type { TableTotalDefinition } from "./features/table-totals";
import type { CellBorderWrite } from "./features/cell-borders";
import type { BorderPreset } from "@msheet/core/borders";
import type { BorderStyle } from "@msheet/core/types";
import type { CellFormattingWrite, CellFormattingPatch } from "./features/cell-formatting";
import type { PivotDefinition } from "@msheet/pivot";
import type { StoredDomain } from "./model/value";
import type { Immutable } from "./internal/owned-data";
import type { WorkbookSettings } from "./model/workbook";
import type { CellCoord, NamedRangeScope, SpreadsheetTableStyleOptions, WorksheetFilterCriterion, WorksheetFilterSort } from "@msheet/core/types";
/** Semantic command descriptors. More command families are ported here as their
 * complete preparation/derivation paths become available. */
export type WorkbookCommand = SingleWorkbookCommand
  | { readonly kind: "workbook.batch"; readonly commands: readonly SingleWorkbookCommand[] };

export type SlicerPresentationDefinition = Pick<import("@msheet/core/types").PivotSlicerSheetObject, "sheetId" | "name" | "anchor" | "zIndex"> & (
  {readonly presentation: "list"} | {readonly presentation: "timeline"; readonly timelineLevel?: import("@msheet/core/types").PivotTimelineLevel}
);

export type SlicerCreationDefinition = Omit<import("@msheet/core/types").PivotSlicerSheetObject, "id" | "kind" | "slicer"> & {
  readonly slicer: Omit<import("@msheet/core/types").PivotSlicerSheetObjectSpec, "selectedMemberKeys">;
};

export type ChartDefinition = Omit<import("./model/chart").ChartSheetObject, "id" | "kind">;

export type ImageDefinition = Omit<import("@msheet/core/types").ImageSheetObject, "id" | "kind">;

export type DataValidationDefinition = Immutable<Omit<DataValidationRule, "id">>;

export type PivotCreationSource = {readonly kind: "existing"; readonly sourceId: string} | PivotSourceDefinition;

export type WorkbookFilterTarget = {readonly kind: "range"; readonly sheetId: string; readonly filterId?: string}
  | {readonly kind: "table"; readonly sheetId: string; readonly tableId: string};

export type PivotSourceDefinition =
  | Immutable<Omit<import("@msheet/pivot").PivotRegionSource, "id" | "revision" | "refreshPolicy">> & {readonly refreshPolicy?: "manual" | "onSourceChange"}
  | {readonly kind: "range"; readonly sheetId: string; readonly range: {readonly start: CellCoord; readonly end: CellCoord}; readonly fieldIds: readonly string[]; readonly refreshPolicy?: "manual" | "onSourceChange"}
  | {readonly kind: "table"; readonly tableId: string; readonly refreshPolicy?: "manual" | "onSourceChange"};

export type WorkbookFillOptions = {readonly direction: "down" | "up" | "left" | "right"} & (
  {readonly kind: "copy"} | {readonly kind: "series"; readonly seriesType: "number" | "date" | "weekday" | "month" | "text-number";
    readonly step: number; readonly stopValue?: number | string}
);

export type WorkbookPasteSpecialOptions = Omit<import("./features/paste-special-cells").PasteSpecialCellOptions, "mode"> & {readonly mode: "values" | "formula" | "column-width" | "validation" | "formats"};

export type SingleWorkbookCommand =
  | {readonly kind: "workbook.ensureGrid"; readonly rows: number; readonly cols: number}
  | {readonly kind: "sheet.ensureGrid"; readonly sheetId: string; readonly rows: number; readonly cols: number}
  | {readonly kind: "range.pasteSpecial"; readonly sources: readonly WorkbookRangeCopySource[]; readonly targetSheetId: string; readonly targetRange: CellRange; readonly options: WorkbookPasteSpecialOptions}
  | {readonly kind: "range.autofill"; readonly sheetId: string; readonly source: CellRange; readonly target: CellCoord}
  | {readonly kind: "range.fill"; readonly sheetId: string; readonly range: CellRange; readonly options: WorkbookFillOptions}
  | {readonly kind: "range.pasteRegions"; readonly sources: readonly WorkbookRangeCopySource[]; readonly targetSheetId: string; readonly targetStart: CellCoord}
  // snapshot.captureRange accepts whole-axis sentinels and returns finite range
  // geometry plus axis intent. Paste destinations are ordinary edge coordinates.
  | {readonly kind: "range.paste"; readonly source: WorkbookRangeCopySource; readonly targetSheetId: string; readonly targetStart: CellCoord;
      readonly targetPlacement?: {readonly kind: "overwrite"} | {readonly kind: "insertCells"; readonly shift: "down" | "right"}}
  | {readonly kind: "range.copy"; readonly sourceSheetId: string; readonly sourceRange: CellRange; readonly targetSheetId: string; readonly targetStart: CellCoord}
  // sourceRange accepts WHOLE_AXIS_END sentinels for whole-axis moves; finite
  // ranges spanning the grid remain finite. Axis moves require edge overwrite.
  | {readonly kind: "range.move"; readonly sourceSheetId: string; readonly sourceRange: CellRange; readonly targetSheetId: string; readonly targetStart: CellCoord;
      readonly targetPlacement?: {readonly kind: "overwrite"} | {readonly kind: "insertCells"; readonly shift: "down" | "right"}}
  /** cells.formatRanges and Clear formatting/all commands encode whole columns with rows 0..WHOLE_AXIS_END.row,
   * whole rows with columns 0..WHOLE_AXIS_END.col, and whole sheet with both.
   * All other ranges must be inside the finite grid. Content clears do not use this encoding. */
  | {readonly kind: "cells.clearFormatting" | "cells.clearAll"; readonly sheetId: string; readonly ranges: readonly CellRange[]}
  | {readonly kind: "cells.clearContent"; readonly sheetId: string; readonly ranges: readonly CellRange[]}
  | {readonly kind: "sheet.spliceAxis"; readonly sheetId: string; readonly axis: "row" | "column"; readonly operation: "insert" | "delete"; readonly index: number; readonly count: number}
  | {readonly kind: "range.shiftCells"; readonly sheetId: string; readonly range: CellRange; readonly axis: "row" | "column"; readonly operation: "insert" | "delete"}
  | {readonly kind: "cells.trimWhitespace"; readonly sheetId: string; readonly ranges: readonly CellRange[]}
  | {readonly kind: "slicer.setPresentation"; readonly objectId: string; readonly definition: SlicerPresentationDefinition}
  | {readonly kind: "slicer.setConnections"; readonly objectId: string; readonly pivotIds: readonly string[]}
  | {readonly kind: "slicer.setSelection"; readonly objectId: string; readonly values: readonly import("./model/value").StoredValue[] | null}
  | {readonly kind: "slicer.create"; readonly definition: SlicerCreationDefinition}
  | {readonly kind: "slicer.delete"; readonly objectIds: readonly string[]}
  | {readonly kind: "chart.create"; readonly definition: ChartDefinition}
  | {readonly kind: "object.duplicate"; readonly objectId: string}
  | {readonly kind: "chart.update"; readonly objectId: string; readonly definition: ChartDefinition}
  | {readonly kind: "chart.delete"; readonly objectIds: readonly string[]}
  | {readonly kind: "image.create"; readonly definition: ImageDefinition}
  | {readonly kind: "image.update"; readonly objectId: string; readonly definition: ImageDefinition}
  | {readonly kind: "image.delete"; readonly objectIds: readonly string[]}
  | {readonly kind: "sheet.setPrintSettings"; readonly sheetId: string; readonly settings: WorksheetPrintSettings | null}
  | {readonly kind: "outline.create"; readonly sheetId: string; readonly axis: "row" | "column"; readonly start: number; readonly end: number; readonly collapsed: boolean}
  | {readonly kind: "outline.setCollapsed"; readonly sheetId: string; readonly axis: "row" | "column"; readonly groupId: string; readonly collapsed: boolean}
  | {readonly kind: "outline.setCollapsedMany"; readonly sheetId: string; readonly axis: "row" | "column"; readonly writes: readonly {readonly groupId: string; readonly collapsed: boolean}[]}
  | {readonly kind: "outline.remove"; readonly sheetId: string; readonly axis: "row" | "column"; readonly groupIds: readonly string[]}
  | {readonly kind: "cells.merge"; readonly sheetId: string; readonly range: CellRange; readonly mode: "all" | "horizontal" | "vertical"; readonly coveredContent: "reject" | "discard"}
  | {readonly kind: "cells.unmerge"; readonly sheetId: string; readonly range: CellRange}
  | {readonly kind: "sheet.protect"; readonly sheetId: string; readonly definition: WorksheetProtectionDefinition}
  | {readonly kind: "sheet.unprotect"; readonly sheetId: string}
  | {readonly kind: "cells.annotate"; readonly sheetId: string; readonly writes: readonly CellAnnotationWrite[]}
  | {readonly kind: "dataValidation.apply"; readonly sheetId: string; readonly sourceRuleId?: string; readonly definition: DataValidationDefinition}
  | {readonly kind: "dataValidation.create"; readonly sheetId: string; readonly definition: DataValidationDefinition}
  | {readonly kind: "dataValidation.update"; readonly sheetId: string; readonly ruleId: string; readonly definition: DataValidationDefinition}
  | {readonly kind: "dataValidation.clearRanges"; readonly sheetId: string; readonly ranges: readonly CellRange[]}
  | {readonly kind: "dataValidation.remove"; readonly sheetId: string; readonly ruleIds: readonly string[]}
  | { readonly kind: "table.setStyle"; readonly tableId: string; readonly options: Readonly<Partial<SpreadsheetTableStyleOptions>> }
  | { readonly kind: "table.resizeColumns"; readonly tableId: string; readonly columns: number; readonly totalsContentPolicy: "reject" | "replace" }
  | { readonly kind: "table.resizeRows"; readonly tableId: string; readonly bodyRows: number; readonly newRowsPolicy: "preserve" | "replace"; readonly totalsContentPolicy: "reject" | "replace" }
  | { readonly kind: "table.setTotalsVisible"; readonly tableId: string; readonly visible: boolean }
  | { readonly kind: "table.setColumnTotal"; readonly tableId: string; readonly columnId: string; readonly total: TableTotalDefinition }
  | { readonly kind: "table.setColumnFormula"; readonly tableId: string; readonly columnId: string; readonly formula: string | null; readonly overridePolicy: "preserve" | "replace" }
  | { readonly kind: "range.sort"; readonly sheetId: string; readonly range: {readonly start: CellCoord; readonly end: CellCoord}; readonly hasHeaders: boolean; readonly keys: readonly WorksheetFilterSort[] }
  | { readonly kind: "range.removeDuplicates"; readonly sheetId: string; readonly range: {readonly start: CellCoord; readonly end: CellCoord}; readonly hasHeaders: boolean; readonly columnIndexes: readonly number[] }
  | { readonly kind: "table.removeDuplicates"; readonly tableId: string; readonly columnIndexes: readonly number[] }
  | { readonly kind: "table.sort"; readonly tableId: string; readonly keys: readonly WorksheetFilterSort[] }
  | { readonly kind: "sheet.setAxisVisibility"; readonly sheetId: string; readonly axis: "row" | "column"; readonly writes: readonly AxisVisibilityWrite[] }
  | { readonly kind: "sheet.setAxisRangeVisibility"; readonly sheetId: string; readonly axis: "row" | "column"; readonly ranges: readonly AxisVisibilityRange[]; readonly hidden: boolean }
  | { readonly kind: "filter.set"; readonly target: WorkbookFilterTarget; readonly range?: {readonly start: CellCoord; readonly end: CellCoord}; readonly hasHeaders?: boolean; readonly hasTotals?: boolean; readonly criteria: Readonly<Record<number, WorksheetFilterCriterion>> }
  | { readonly kind: "filter.reapply"; readonly target: WorkbookFilterTarget }
  | { readonly kind: "filter.remove"; readonly target: WorkbookFilterTarget }
  | { readonly kind: "table.spliceColumns"; readonly tableId: string; readonly operation: "insert" | "delete"; readonly index: number; readonly count: number }
  | { readonly kind: "table.spliceRows"; readonly tableId: string; readonly operation: "insert" | "delete"; readonly index: number; readonly count: number }
  | { readonly kind: "table.convertToRange"; readonly tableId: string; readonly hiddenHeaderPolicy: "reveal" | "reject" }
  | { readonly kind: "table.delete"; readonly tableIds: readonly string[] }
  | { readonly kind: "table.rename"; readonly tableId: string; readonly name: string }
  | { readonly kind: "table.create"; readonly sheetId: string; readonly start: CellCoord; readonly end?: CellCoord; readonly name?: string; readonly hasHeaders?: boolean }
  | {readonly kind: "pivot.showDetails"; readonly sheetId: string; readonly cell: CellCoord; readonly sheetName: string}
  | { readonly kind: "pivot.createOnNewSheet"; readonly name: string; readonly sheetName: string; readonly source: PivotCreationSource; readonly definition: StoredDomain<PivotDefinition> }
  | { readonly kind: "pivot.duplicate"; readonly pivotId: string; readonly name: string; readonly sheetId: string; readonly anchor: CellCoord }
  | { readonly kind: "pivot.create"; readonly name: string; readonly sheetId: string; readonly anchor: CellCoord; readonly source: PivotCreationSource; readonly definition: StoredDomain<PivotDefinition> }
  | { readonly kind: "pivot.setDefinitions"; readonly updates: readonly {readonly pivotId: string; readonly definition: StoredDomain<PivotDefinition>}[] }
  | { readonly kind: "pivot.setPlacements"; readonly updates: readonly {readonly pivotId: string; readonly sheetId: string; readonly anchor: CellCoord}[] }
  | { readonly kind: "pivot.setSources"; readonly updates: readonly {readonly sourceId: string; readonly source: PivotSourceDefinition}[] }
  | { readonly kind: "pivot.rename"; readonly pivotId: string; readonly name: string }
  | { readonly kind: "pivot.deleteSources"; readonly sourceIds: readonly string[] }
  | { readonly kind: "pivot.delete"; readonly pivotIds: readonly string[] }
  | { readonly kind: "pivot.refresh"; readonly pivotIds: readonly string[] }
  | {readonly kind: "workbook.setColorTheme"; readonly colorTheme: ColorTheme; readonly expectedColorTheme: ColorTheme}
  | { readonly kind: "workbook.setSettings"; readonly settings: Partial<WorkbookSettings> }
  | { readonly kind: "workbook.recalculate"; readonly mode: "all" | "volatile" }
  | { readonly kind: "name.setFormula"; readonly name: string; readonly sheetId: string; readonly baseCell: CellCoord; readonly refersTo: string; readonly scope?: NamedRangeScope; readonly comment?: string }
  | { readonly kind: "name.setRange"; readonly name: string; readonly sheetId: string; readonly start: CellCoord; readonly end?: CellCoord; readonly scope?: NamedRangeScope; readonly comment?: string }
  | { readonly kind: "name.setPivotResult"; readonly name: string; readonly pivotId: string; readonly scope?: NamedRangeScope; readonly comment?: string }
  | { readonly kind: "name.setComment"; readonly name: string; readonly scope?: NamedRangeScope; readonly comment: string }
  | { readonly kind: "name.rename"; readonly name: string; readonly newName: string; readonly scope?: NamedRangeScope }
  | { readonly kind: "name.remove"; readonly name: string; readonly scope?: NamedRangeScope }
  | { readonly kind: "sheet.setDimensions"; readonly sheetId: string; readonly axis: "row" | "column"; readonly writes: readonly DimensionWrite[] }
  | { readonly kind: "sheet.delete"; readonly sheetId: string }
  | { readonly kind: "sheet.rename"; readonly sheetId: string; readonly name: string }
  | { readonly kind: "sheet.create"; readonly name: string; readonly index?: number }
  | { readonly kind: "sheet.createFromRows"; readonly name: string; readonly rows: readonly (readonly string[])[]; readonly options?: WorkbookRowImportOptions }
  | { readonly kind: "sheet.moveBefore"; readonly sheetId: string; readonly beforeSheetId: string | null }
  | { readonly kind: "sheet.duplicate"; readonly sheetId: string; readonly beforeSheetId: string | null }
  | { readonly kind: "sheet.reorder"; readonly sheetIds: readonly string[] }
  | { readonly kind: "cells.borders"; readonly sheetId: string; readonly writes: readonly CellBorderWrite[] }
  | { readonly kind: "cells.borderPreset"; readonly sheetId: string; readonly ranges: readonly CellRange[]; readonly preset: BorderPreset; readonly style: Partial<BorderStyle> }
  | { readonly kind: "cells.format"; readonly sheetId: string; readonly writes: readonly CellFormattingWrite[] }
  | { readonly kind: "cells.formatRanges"; readonly sheetId: string; readonly ranges: readonly CellRange[]; readonly format: CellFormattingPatch }
  | { readonly kind: "conditionalFormat.duplicate"; readonly sheetId: string; readonly ruleId: string }
  | { readonly kind: "conditionalFormat.remove"; readonly sheetId: string; readonly ruleIds: readonly string[] }
  | { readonly kind: "conditionalFormat.clearRanges"; readonly sheetId: string; readonly ranges: readonly CellRange[] }
  | { readonly kind: "conditionalFormat.create"; readonly position?: "first" | "last"; readonly sheetId: string; readonly definition: ConditionalFormatDefinition }
  | { readonly kind: "conditionalFormat.update"; readonly sheetId: string; readonly ruleId: string; readonly definition: ConditionalFormatDefinition }
  | { readonly kind: "conditionalFormat.reorder"; readonly sheetId: string; readonly ruleIds: readonly string[] }
  | { readonly kind: "cells.write"; readonly expectedRevision?: number; readonly sheetId: string; readonly writes: readonly { readonly row: number; readonly col: number; readonly input: string; readonly interpretation?: "auto" | "text"; readonly formulaMode?: "user" | "canonical" }[] }
  /** Ordinary single-cell editing, including table growth and calculated-column inference. */
  | { readonly kind: "cells.edit"; readonly expectedRevision?: number; readonly sheetId: string; readonly row: number; readonly col: number; readonly input: string }
  /** One grouped user edit, including table inference across all written cells. */
  | { readonly kind: "cells.editMany"; readonly expectedRevision?: number; readonly sheetId: string; readonly writes: readonly {readonly row: number; readonly col: number; readonly input: string}[] }
  | { readonly kind: "sheet.setVisibility"; readonly sheetId: string; readonly visibility: "visible" | "hidden" }
  | { readonly kind: "sheet.setZoom"; readonly sheetId: string; readonly zoom: number }
  | { readonly kind: "sheet.setGridlines"; readonly sheetId: string; readonly visible: boolean }
  | { readonly kind: "sheet.setTabColor"; readonly sheetId: string; readonly color: string | null }
  | { readonly kind: "sheet.setFreeze"; readonly sheetId: string; readonly rows: number; readonly cols: number }
  | { readonly kind: "workbook.rememberColor"; readonly color: string };
