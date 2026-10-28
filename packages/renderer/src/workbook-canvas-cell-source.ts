import {packCellKey, type CellKey} from "@msheet/core/cell-address";
import { getWorkbookCellReadModel, getWorkbookCellReadModels, type WorkbookCellReadModel, type WorkbookSessionSnapshot } from "@msheet/session/runtime";
import type { GridLayoutMetrics, GridWindow } from "@msheet/grid-layout";
import { buildCanvasCellModelsForWindow, createCanvasCellSourceProvider } from "./sheet-canvas-cell-model";
import { getCanvasCellWrapStyle } from "./sheet-canvas-cell-style";
import { getCanvasOverflowTextClipRectForReader } from "./sheet-canvas-overflow-clip";
import { DEFAULT_HYPERLINK_TEXT_COLOR } from "./hyperlink-style";
import { getCanvasPivotTableCellStyle } from "./sheet-canvas-pivot-table-style";

export interface WorkbookCanvasCellSourceOptions {
  readonly sheetId?: string;
  readonly scale?: number;
  readonly showFormulas?: boolean;
}

const scopes = new WeakMap<WorkbookSessionSnapshot["workbook"], Map<string, object>>();

function canvasContentScope(snapshot: WorkbookSessionSnapshot, sheetId: string, scale: number, showFormulas: boolean) {
  let variants = scopes.get(snapshot.workbook);
  if (!variants) {variants = new Map(); scopes.set(snapshot.workbook, variants);}
  const editing = snapshot.editing?.sheetId === sheetId ? snapshot.editing.cell : null;
  const key = JSON.stringify([sheetId, scale, showFormulas, editing?.row, editing?.col]);
  let scope = variants.get(key);
  if (!scope) {
    if (variants.size >= 64) variants.clear();
    scope = {}; variants.set(key, scope);
  }
  return scope;
}

export function buildWorkbookCanvasCells(snapshot: WorkbookSessionSnapshot, layout: GridLayoutMetrics, window: GridWindow, options: WorkbookCanvasCellSourceOptions = {}) {
  const sheetId = options.sheetId ?? snapshot.activeSheetId;
  return buildCanvasCellModelsForWindow({...createWorkbookCanvasCellSource(snapshot, layout, options), layout, window,
    tables: Object.values(snapshot.workbook.tables).filter(table => table.sheetId === sheetId)});
}

/** Canvas projection of a captured session; no legacy workbook or cell codec. */
export function createWorkbookCanvasCellSource(snapshot: WorkbookSessionSnapshot, layout: GridLayoutMetrics, options: WorkbookCanvasCellSourceOptions = {}) {
  const sheetId = options.sheetId ?? snapshot.activeSheetId, sheet = snapshot.workbook.sheet(sheetId);
  const scale = options.scale ?? 1;
  const showFormulas = options.showFormulas ?? false;
  if (!Number.isFinite(scale) || scale <= 0) throw new RangeError("Canvas scale must be positive and finite.");
  if (layout.rowBoundaries.length !== sheet.rows + 1 || layout.columnBoundaries.length !== sheet.columns + 1)
    throw new RangeError("Canvas layout must match its worksheet dimensions.");
  const cache = new Map<CellKey, WorkbookCellReadModel>();
  const retain = (model: WorkbookCellReadModel) => {
    if (cache.size >= 20_000) cache.clear();
    cache.set(packCellKey(model.coord.row, model.coord.col), model);
    return model;
  };
  const displayText = (model: WorkbookCellReadModel) => model.isEditing || model.hidden || model.checkbox && model.checkbox.state !== "invalid" ? ""
    : showFormulas && /^[=+]/.test(model.cell?.input.trimStart() ?? "") ? model.cell!.input : model.display.text;
  const scope = canvasContentScope(snapshot, sheetId, scale, showFormulas);
  return createCanvasCellSourceProvider({layout, scale, cacheScope: scope, renderKey: scope,
    reader: {
      createReadContext: () => undefined,
      getCellReadModel: (row, col) => cache.get(packCellKey(row, col)) ?? retain(getWorkbookCellReadModel(snapshot, {row, col}, sheetId)),
      getCellReadModels: bounds => {
        const models = getWorkbookCellReadModels(snapshot, bounds, sheetId);
        for (const model of models) retain(model);
        return models;
      },
    },
    resolveDisplayText: displayText,
    resolveTextAlign: model => model.textAlign,
    resolveTextColorOverride: model => model.textColor || ((model.cell?.hyperlink || model.cell?.formulaHyperlinkTarget!==undefined) ? DEFAULT_HYPERLINK_TEXT_COLOR : null),
    resolveTextClipRect: ({model, rect, resolveCellReadModel, window}) => getCanvasOverflowTextClipRectForReader({
      bounds: model.bounds, layout, rect, resolveCellReadModel, window, textAlign: model.textAlign, wrapStyle: getCanvasCellWrapStyle(model.cell),
      resolveCellBackgroundColor: cell => cell.cell?.format?.bgColor ?? getCanvasPivotTableCellStyle(cell.pivotTableStyle)?.backgroundColor ?? null,
      resolveCellDataBar: cell => cell.cell?.format?.dataBar,
      resolveCellIconSet: cell => cell.cell?.format?.iconSet,
      resolveCellDisplayText: displayText,
      resolveCellIsBlank: cell => Boolean(cell.checkbox && cell.checkbox.state !== "invalid") || !cell.cell || cell.cell.input === "" && !cell.cell.format?.displayFormat && (cell.cell.value === null || cell.cell.value === ""),
      resolveCellIsMerged: cell => cell.isMerged,
      resolveCellBlocksOverflow: cell => Boolean(cell.checkbox && cell.checkbox.state !== "invalid" && !cell.isEditing && !cell.hidden),
    }),
  });
}
