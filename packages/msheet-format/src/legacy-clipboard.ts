import {createBorderEdgeKey, getOwnerCellForBorderEdge, parseBorderEdgeKey} from "@msheet/core/borders";
import {normalizeBounds} from "@msheet/core/bounds";
import type {CellCoord, CellRange} from "@msheet/core/types";

export const LEGACY_WORKBOOK_CLIPBOARD_MIME = "application/x-msheet";
type RecordData = Record<string, unknown>;
const record = (input: unknown): RecordData => {
  if (!input || typeof input !== "object" || Array.isArray(input)) throw new TypeError("Expected clipboard record.");
  return input as RecordData;
};
const coord = (input: unknown): CellCoord => {
  const value = record(input);
  if (!Number.isSafeInteger(value.row) || !Number.isSafeInteger(value.col) || (value.row as number) < 0 || (value.col as number) < 0) throw new TypeError("Invalid clipboard coordinate.");
  return {row: value.row as number, col: value.col as number};
};
const list = (input: unknown): unknown[] => {if (!Array.isArray(input)) throw new TypeError("Expected clipboard list."); return input;};
const contains = (range: CellRange, cell: CellCoord) => cell.row >= range.start.row && cell.row <= range.end.row && cell.col >= range.start.col && cell.col <= range.end.col;
const value = (input: unknown): unknown => {
  if (input && typeof input === "object" && !Array.isArray(input) && "type" in input && !("kind" in input)) return {kind: "error", ...input};
  return input;
};

/** Compatibility mapping for the former browser JSON payload. Runtime range
 * document decoding remains authoritative for cell, border and rule validity. */
export function decodeLegacyWorkbookClipboard(encoded: string, text?: string): unknown[] | null {
  if (!encoded || encoded.length > 8_000_000) return null;
  try {
    let work = 0;
    const charge = (units = 1) => {work += units; if (work > 4_000_000) throw new RangeError("Legacy clipboard mapping limit exceeded.");};
    const root = record(JSON.parse(encoded)), clipboard = record(root.clipboard);
    // New producers bind their compatibility flavor to the same visible text
    // as the native flavor. Old producers without this field remain readable.
    if (root.text !== undefined && (typeof root.text !== "string" || root.text !== text)) return null;
    if (root.clipboardMode !== "copy" && root.clipboardMode !== "cut") return null;
    const bounds = record(clipboard.bounds), first = coord(bounds.topLeft), last = coord(bounds.bottomRight);
    if (last.row < first.row || last.col < first.col || last.row >= Number.MAX_SAFE_INTEGER - 1 || last.col >= Number.MAX_SAFE_INTEGER - 1) return null;
    const rows = last.row - first.row + 1, cols = last.col - first.col + 1;
    if (rows > 250_000 / cols) return null;
    const absolute = (input: unknown) => {const relative = coord(input);
      if (relative.row >= rows || relative.col >= cols) throw new TypeError("Clipboard coordinate exceeds selection.");
      return {row: first.row + relative.row, col: first.col + relative.col};};
    const area = (input: unknown): CellRange => {const range = record(input), normalized = normalizeBounds({start: absolute(range.start), end: absolute(range.end)});
      if (range.sheet !== undefined) throw new TypeError("Clipboard range must be local.");
      return {start: normalized.topLeft, end: normalized.bottomRight};};
    const selections = clipboard.ranges === undefined || list(clipboard.ranges).length === 0 ? [{start: first, end: last}] : list(clipboard.ranges).map(area);
    if (selections.length > 1024) return null;
    const capturedValues: {row: number; col: number; data: unknown}[] = [];
    let completeValues = true;
    const cells = Object.entries(record(clipboard.cells)).flatMap(([key, input]) => {
      const match = /^(0|[1-9]\d*),(0|[1-9]\d*)$/.exec(key);
      if (!match) throw new TypeError("Invalid clipboard cell key.");
      const at = absolute({row: Number(match[1]), col: Number(match[2])});
      if (!selections.some(range => {charge(); return contains(range, at);})) throw new TypeError("Clipboard contains an unselected cell.");
      if (input === null) return [];
      const cell = record(input);
      if (typeof cell.input !== "string" || Object.keys(cell).some(key => !["input", "format", "hyperlink", "note", "commentThread", "calculatedValue", "materializedValue", "valueText"].includes(key)))
        throw new TypeError("Invalid legacy clipboard cell.");
      const materialized = cell.materializedValue === undefined ? null : record(cell.materializedValue);
      const calculated = materialized ? materialized.value : cell.calculatedValue;
      if (calculated === undefined) completeValues = false;
      else if (calculated !== null) capturedValues.push({...at, data: value(calculated)});
      const expression = /^\s*[=+]([\s\S]*)$/.exec(cell.input)?.[1] ?? null;
      const content = !materialized && expression !== null ? {kind: "formula", formula: `=${expression}`}
        : {kind: "literal", input: cell.input, value: value(materialized ? materialized.value : cell.calculatedValue),
          ...(materialized?.source === undefined ? {} : {source: materialized.source})};
      return [{...at, data: {...Object.fromEntries(["format", "hyperlink", "note", "commentThread"].filter(key => cell[key] !== undefined).map(key => [key, cell[key]])), content}}];
    });
    const columnWidths: Record<number, number> | undefined = clipboard.columnWidths === undefined ? undefined : {};
    if (columnWidths) for (const [key, width] of Object.entries(record(clipboard.columnWidths))) {
      charge();
      const column = Number(key);
      if (String(column) !== key || !Number.isSafeInteger(column) || column < 0 || column >= cols
        || width !== null && (typeof width !== "number" || !Number.isFinite(width) || width < 0)) throw new TypeError("Invalid legacy column width.");
      if (width !== null) columnWidths[first.col + column] = width as number;
    }
    const borders = Object.entries(record(clipboard.borderEdges ?? {})).map(([key, input]) => {
      const edge = parseBorderEdgeKey(key);
      if (!edge || createBorderEdgeKey(edge.axis, edge.line, edge.offset) !== key || edge.line < 0 || edge.offset < 0) throw new TypeError("Invalid clipboard border key.");
      const absoluteKey = createBorderEdgeKey(edge.axis, edge.line + (edge.axis === "horizontal" ? first.row : first.col), edge.offset + (edge.axis === "horizontal" ? first.col : first.row));
      return [absoluteKey, record(input)] as const;
    });
    const rules = (input: unknown, family: "validation" | "format") => list(input ?? []).map(input => {
      const rule = record(input), ranges = list(rule.ranges).map(area);
      if (!ranges.length || typeof rule.id !== "string") throw new TypeError("Invalid clipboard rule.");
      const id = `legacy-${family}:${rule.id}`;
      if (family === "validation") {
        const condition = record(rule.condition);
        return {...rule, id, ranges, condition: {...condition, ...(condition.formulaAnchor === undefined ? {} : {formulaAnchor: absolute(condition.formulaAnchor)})}};
      }
      return {...rule, id, ranges, formulaAnchor: ranges[0].start};
    });
    const validation = rules(clipboard.dataValidationRules, "validation"), formats = rules(clipboard.conditionalFormats, "format");
    const clipRules = (items: ReturnType<typeof rules>, selection: CellRange) => items.flatMap(rule => {
      charge();
      const ranges = rule.ranges.flatMap(range => {
        charge();
        const start = {row: Math.max(range.start.row, selection.start.row), col: Math.max(range.start.col, selection.start.col)};
        const end = {row: Math.min(range.end.row, selection.end.row), col: Math.min(range.end.col, selection.end.col)};
        return start.row <= end.row && start.col <= end.col ? [{start, end}] : [];
      });
      return ranges.length ? [{...rule, ranges}] : [];
    });
    return selections.map(selection => ({range: selection,
      ...(completeValues ? {values: capturedValues.filter(cell => {charge(); return contains(selection, cell);})} : {}), sheet: {id: clipboard.sourceSheetId, name: clipboard.sourceSheetName,
      gridRows: last.row + 1, gridCols: last.col + 1,
      ...(columnWidths ? {columnWidths: Object.fromEntries(Object.entries(columnWidths).filter(([column]) => {
        charge(); return Number(column) >= selection.start.col && Number(column) <= selection.end.col;
      }))} : {}), cells: cells.filter(cell => {charge(); return contains(selection, cell);}),
      borderEdges: Object.fromEntries(borders.flatMap(([key, edge]) => {
        charge();
        const ref = parseBorderEdgeKey(key)!;
        const owners = Object.fromEntries(["start", "end"].flatMap(owner => {
          const at = getOwnerCellForBorderEdge(ref, owner as "start" | "end");
          return edge[owner] !== undefined && at && contains(selection, at) ? [[owner, edge[owner]]] : [];
        }));
        return Object.keys(owners).length ? [[key, owners]] : [];
      })), dataValidationRules: clipRules(validation, selection), conditionalFormats: clipRules(formats, selection)}}));
  } catch {return null;}
}
