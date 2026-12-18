import {promoteAndSettle} from "../model/rich-cell-text";
import {equalLiteralText} from "../model/equal-literal-text";
import { isCellCoordinate } from "@msheet/core/cell-address";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import {readEnvironmentNumeric} from "../formula-environment";
import { createCellDataFromInput, isFormulaInput } from "@msheet/formula-language";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { CellEditor, readStoredCell, type CellStore } from "../internal/cell-store";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";
import type { AuthoredCell, CellContent, WorkbookSettings } from "../model/workbook";
import { storeValue } from "../model/value";
import {readAuthoredFormat, axisBaseAt, settleRecordFormat, type AuthoredFormatSource} from "./authored-format-base";

export interface CellInputWrite { readonly row: number; readonly col: number; readonly input: string; readonly interpretation?: "auto" | "text"; readonly formulaMode?: "user" | "canonical"; readonly preserveDisplayFormat?: boolean }

/** Authored-cell preparation only. The dispatcher must derive calculation from
 * the returned actual changes before publication. No workbook is accessible. */
function* planCellInputEditor(
  cells: CellStore<AuthoredCell>,
  writes: readonly CellInputWrite[],
  settings: Immutable<WorkbookSettings>,
  functionRegistry?: FormulaFunctionRegistryReadView,
  axisFormats: Pick<AuthoredFormatSource, "rowFormats" | "columnFormats"> = {},
) {
  const formatSource = {cells, rowFormats: axisFormats.rowFormats, columnFormats: axisFormats.columnFormats};
  const entries = ownData(writes);
  const editor = new CellEditor<AuthoredCell>(cells, new PackedCellCodec<AuthoredCell>());
  const unformattedInputs = new Map<string, Map<string, Immutable<AuthoredCell>>>();
  let workSinceCheckpoint = 0;
  let requiredRows = 0;
  let requiredCols = 0;
  for (const entry of entries) {
    if (workSinceCheckpoint === 128) {workSinceCheckpoint = 0; yield;}
    workSinceCheckpoint++;
    if (!entry || typeof entry !== "object" || typeof entry.input !== "string"
      || entry.interpretation !== undefined && entry.interpretation !== "auto" && entry.interpretation !== "text"
      || entry.formulaMode !== undefined && entry.formulaMode !== "user" && entry.formulaMode !== "canonical"
      || !isCellCoordinate(entry.row, entry.col)) {
      throw new TypeError("Cell input requires text and valid coordinates.");
    }
    requiredRows = Math.max(requiredRows, entry.row + 1);
    requiredCols = Math.max(requiredCols, entry.col + 1);
    const previous = editor.read(entry.row, entry.col);
    const rich = previous.present && previous.value.content.kind === "literal" && previous.value.content.runs;
    // Exact empty input removes a plain content-only cell. Rich text must first
    // promote its first-run font through the normal parser/metadata path.
    if (entry.input === "" && !rich && (!previous.present || Object.keys(previous.value).every(key => key === "content"))) {
      editor.delete(entry.row, entry.col);
      continue;
    }
    const format = readAuthoredFormat(formatSource, entry.row, entry.col, previous);
    let cache: Map<string, Immutable<AuthoredCell>> | undefined;
    if (format === undefined) {
      const policy = `${entry.interpretation ?? "auto"}:${entry.formulaMode ?? "user"}:${entry.preserveDisplayFormat ?? false}`;
      cache = unformattedInputs.get(policy);
      if (!cache) {cache = new Map(); unformattedInputs.set(policy, cache);}
    }
    let parsedCell = cache?.get(entry.input);
    if (!parsedCell) {
      const options = {...settings, numericBackend: readEnvironmentNumeric(functionRegistry), formulaMode: entry.formulaMode, preserveDisplayFormat: entry.preserveDisplayFormat, format, functionRegistry};
      const parsed = entry.interpretation === "text" && entry.input !== ""
        ? {input: entry.input.startsWith("'") || isFormulaInput(entry.input)
            || createCellDataFromInput(entry.input, options).source?.kind !== "text" ? `'${entry.input}` : entry.input,
          value: entry.input, source: {kind: "text" as const}, format: options.format}
        : createCellDataFromInput(entry.input, options);
      // A leading apostrophe is editor syntax; explicit text owns its literal value.
      if (entry.interpretation !== "text" && entry.input.startsWith("'")) parsed.value = entry.input.slice(1);
      const content: CellContent = parsed.source?.kind === "formula"
        ? {kind: "formula", formula: parsed.input}
        : {kind: "literal", input: parsed.input, value: storeValue(parsed.value),
            ...(parsed.source ? {source: parsed.source} : {})};
      parsedCell = ownData({content, ...(parsed.format ? {format: parsed.format} : {})});
      cache?.set(entry.input, parsedCell);
    }
    // Share only owned, coordinate-independent parsed data. Settle destination
    // formatting after lookup so explicit default formats still mask axes.
    const unchanged = rich && equalLiteralText(previous.value.content, parsedCell.content);
    const axisBase = axisBaseAt(formatSource, entry.row, entry.col);
    const promotion = rich && !unchanged ? promoteAndSettle(previous.value.content, parsedCell.format, axisBase) : undefined;
    const promoted = promotion ? promotion.promoted : parsedCell.format;
    // Parsing may drop inferred formats. Compare against the original effective
    // format before omitting the record, so changed promotion still masks axes.
    const settled = (!previous.present || previous.value.format === undefined) && equalData(promoted, format)
      ? undefined : promotion ? promotion.settled : settleRecordFormat(parsedCell.format, axisBase);
    let next = parsedCell;
    if (previous.present || settled !== parsedCell.format) {
      const combined = {...(previous.present ? previous.value : {}), ...parsedCell};
      if (unchanged && previous.present) combined.content = previous.value.content;
      if (settled === undefined) delete combined.format;
      else combined.format = settled;
      next = combined;
    }
    if (entry.input === "" && Object.keys(next).every(key => key === "content")) {
      editor.delete(entry.row, entry.col);
      continue;
    }
    const owned = ownData(next);
    const original = readStoredCell(cells, entry.row, entry.col);
    editor.set(entry.row, entry.col, original.present && equalData(original.value, owned)
      ? original.value : owned);
  }
  return {editor, requiredRows, requiredCols};
}

export function* planCellInputs(...args: Parameters<typeof planCellInputEditor>) {
  const {editor, requiredRows, requiredCols} = yield* planCellInputEditor(...args);
  return Object.freeze({...(yield* editor.planFinish()), requiredRows, requiredCols});
}

export function* planCellInputProjection(...args: Parameters<typeof planCellInputEditor>) {
  const {editor, requiredRows, requiredCols} = yield* planCellInputEditor(...args);
  return {...(yield* editor.planFinishProjection()), requiredRows, requiredCols};
}

/** Synchronous hosts consume the same preparation without scheduling pauses. */
export function prepareCellInputs(...args: Parameters<typeof planCellInputs>) {
  const plan = planCellInputs(...args);
  let step = plan.next();
  while (!step.done) step = plan.next();
  return step.value;
}
