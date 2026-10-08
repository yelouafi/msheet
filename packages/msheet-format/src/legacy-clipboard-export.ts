import {createBorderEdgeKey, parseBorderEdgeKey} from "@msheet/core/borders";
import {numericToCanonicalString} from "@msheet/core/numeric";
import type {CellCoord, CellRange} from "@msheet/core/types";
import {exportWorkbookRangeDocument, importWorkbookRangeDocument, importWorkbookRangeDocuments, type WorkbookRangeDocument} from "@msheet/workbook-runtime";

type CapturedSheet = WorkbookRangeDocument["sheet"];
type StoredValue = NonNullable<WorkbookRangeDocument["values"]>[number]["data"];
type FormatRule = NonNullable<CapturedSheet["conditionalFormats"]>[number];
type ValidationRule = NonNullable<CapturedSheet["dataValidationRules"]>[number];
const MAX_LENGTH = 8_000_000;

function legacyValue(value: StoredValue) {
  if (value && typeof value === "object" && value.kind === "error") {
    const {kind: _kind, ...error} = value;
    return error;
  }
  return value;
}

function valueText(value: StoredValue) {
  return value === null ? "" : typeof value !== "object" ? String(value)
    : value.kind === "error" ? value.type : numericToCanonicalString(value);
}

/** Compatibility export for older open pages. Serialized data is always a
 * detached copy and never grants authority to delete cells in its source.
 * Newer formula-history/area-link semantics have no legacy representation;
 * omit this flavor entirely for them, retaining the native rich/text flavors. */
export function encodeLegacyWorkbookClipboard(input: unknown, text?: string): string | null {
  try {
    if (text !== undefined && (typeof text !== "string" || text.length > MAX_LENGTH)) return null;
    const limits = {
      maxMaterializedCells: 1_000_000, maxCellReads: 1_000_000, maxExpressionSteps: 8_000_000,
    };
    const sources = importWorkbookRangeDocuments(input, limits);
    const documents = sources.map(source => exportWorkbookRangeDocument(source));
    const first = {row: Math.min(...documents.map(document => document.range.start.row)),
      col: Math.min(...documents.map(document => document.range.start.col))};
    const last = {row: Math.max(...documents.map(document => document.range.end.row)),
      col: Math.max(...documents.map(document => document.range.end.col))};
    const rows = last.row - first.row + 1, cols = last.col - first.col + 1;
    if (rows > 250_000 / cols) return null;
    let work = 0;
    const charge = (units = 1) => {work += units; if (work > 4_000_000) throw new RangeError("Legacy clipboard mapping limit exceeded.");};
    const relative = (cell: Readonly<CellCoord>) => ({row: cell.row - first.row, col: cell.col - first.col});
    const range = (area: Readonly<CellRange>) => ({start: relative(area.start), end: relative(area.end)});
    const cells: Record<string, unknown> = {}, columnWidths: Record<number, number | null> = {};
    let hasColumnWidths = false;
    const borderEdges: Record<string, Record<string, unknown>> = {};
    const formats = new Map<string, FormatRule>(), validation = new Map<string, ValidationRule>();
    const mergeRule = <T extends FormatRule | ValidationRule>(rules: Map<string, T>, rule: T) => {
      if (rule.formulaBindings?.length || "pivotFormulas" in rule && rule.pivotFormulas) throw new TypeError("Legacy clipboard cannot preserve formula histories.");
      const {ranges, ...fields} = rule;
      const previous = rules.get(rule.id);
      if (previous) {
        const {ranges: previousRanges, ...previousFields} = previous;
        charge(ranges.length + previousRanges.length);
        if (JSON.stringify(fields) !== JSON.stringify(previousFields)) throw new TypeError("Conflicting clipboard rule identity.");
        const unique = new Map([...previousRanges, ...ranges].map(area => [JSON.stringify(area), area]));
        rules.set(rule.id, {...rule, ranges: [...unique.values()]});
      } else rules.set(rule.id, rule);
    };
    for (const document of documents) {
      const {sheet} = document;
      const values = new Map((document.values ?? []).map(cell => [`${cell.row},${cell.col}`, cell.data]));
      const selectedCells = new Map<string, unknown>();
      for (const {row, col, data} of sheet.cells) {
        charge();
        const {content, ...metadata} = data;
        if (metadata.hyperlink?.kind === "range" && metadata.hyperlink.areas) return null;
        const calculated = content.kind === "literal" ? content.value : values.get(`${row},${col}`);
        // Older cells use source.kind to distinguish a text/boolean literal
        // from an input that merely looks like a formula.
        const source = content.kind === "literal" ? content.source ?? (typeof content.value === "string" ? {kind: "text" as const}
          : typeof content.value === "boolean" ? {kind: "boolean" as const} : undefined) : undefined;
        // The legacy engine identifies formulas by their input prefix. A
        // non-text materialized literal must therefore use its literal spelling.
        const input = content.kind === "formula" ? content.formula
          : typeof content.value !== "string" && /^\s*[=+]/.test(content.input) ? valueText(content.value) : content.input;
        const cell = {...metadata, input,
          ...(calculated === undefined ? {} : {calculatedValue: legacyValue(calculated), valueText: valueText(calculated)}),
          ...(content.kind === "literal" ? {materializedValue: {value: legacyValue(content.value),
            ...(source === undefined ? {} : {source})}} : {})};
        const key = `${row - first.row},${col - first.col}`;
        selectedCells.set(key, cell);
      }
      // Explicit selected blanks clear their destination. Gaps between areas
      // remain absent, so disjoint copies never overwrite unselected cells.
      for (let row = document.range.start.row; row <= document.range.end.row; row++)
        for (let col = document.range.start.col; col <= document.range.end.col; col++) {
          charge(); const key = `${row - first.row},${col - first.col}`, cell = selectedCells.get(key) ?? null;
          if (Object.hasOwn(cells, key) && JSON.stringify(cells[key]) !== JSON.stringify(cell)) return null;
          cells[key] = cell;
        }
      if (sheet.columnWidths !== undefined) for (let col = document.range.start.col; col <= document.range.end.col; col++) {
        hasColumnWidths = true;
        charge(); const width = sheet.columnWidths?.[col] ?? null, key = col - first.col;
        if (Object.hasOwn(columnWidths, key) && columnWidths[key] !== width) return null;
        columnWidths[key] = width;
      }
      for (const [key, edge] of Object.entries(sheet.borderEdges)) {
        charge(); const parsed = parseBorderEdgeKey(key)!;
        const target = createBorderEdgeKey(parsed.axis, parsed.line - (parsed.axis === "horizontal" ? first.row : first.col),
          parsed.offset - (parsed.axis === "horizontal" ? first.col : first.row));
        const previous = borderEdges[target] ?? {};
        for (const side of ["start", "end"] as const) if (edge[side]) {
          if (previous[side] && JSON.stringify(previous[side]) !== JSON.stringify(edge[side])) return null;
          previous[side] = edge[side];
        }
        borderEdges[target] = previous;
      }
      for (const rule of sheet.conditionalFormats ?? []) {charge(); mergeRule(formats, rule);}
      for (const rule of sheet.dataValidationRules ?? []) {charge(); mergeRule(validation, rule);}
    }
    // Rebase rule meaning through the runtime's format-neutral projection.
    // Merge populations first so every selected fragment keeps the same anchor.
    const projection = exportWorkbookRangeDocument(importWorkbookRangeDocument({range: {start: first, end: last}, sheet: {
      id: documents[0].sheet.id, name: documents[0].sheet.name, gridRows: documents[0].sheet.gridRows, gridCols: documents[0].sheet.gridCols,
      cells: [], borderEdges: {}, conditionalFormats: [...formats.values()], dataValidationRules: [...validation.values()],
    }}, limits), limits, {ruleFormulaAnchors: "first-covered-cell"}).sheet;
    const conditionalFormats = [...projection.conditionalFormats!].sort((a, b) => a.priority - b.priority).map((rule, priority) => {
      const {formulaBindings: _bindings, formulaAnchor, pivotFormulas: _pivot, ...fields} = rule;
      return {...fields, priority, ranges: rule.ranges.map(range)};
    });
    const dataValidationRules = projection.dataValidationRules!.map(rule => {
      const {formulaBindings: _bindings, ...fields} = rule;
      const condition = rule.condition.kind === "number" || rule.condition.kind === "customFormula"
        ? {...rule.condition, formulaAnchor: relative(rule.condition.formulaAnchor!)} : rule.condition;
      return {...fields, ranges: rule.ranges.map(range), condition};
    });
    const encoded = JSON.stringify({clipboardMode: "copy", ...(text === undefined ? {} : {text}), clipboard: {
      sourceSheetId: documents[0].sheet.id, sourceSheetName: documents[0].sheet.name,
      bounds: {topLeft: first, bottomRight: last}, ranges: documents.map(document => range(document.range)),
      cells, borderEdges, ...(hasColumnWidths ? {columnWidths} : {}), conditionalFormats, dataValidationRules,
    }});
    return encoded.length <= MAX_LENGTH ? encoded : null;
  } catch {return null;}
}
