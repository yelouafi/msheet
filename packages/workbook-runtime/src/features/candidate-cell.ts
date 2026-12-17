import type { CellData } from "../model/cell";
import { isCoordInBounds, normalizeBounds } from "@msheet/core/bounds";

import { readStoredCell, storedCellCoordinatesInRange, type CellStore } from "../internal/cell-store";
import { detachData } from "../internal/detach-data";
import type { Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { GeneratedCell, GeneratedSheet } from "../model/generated-sheet";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";
import { restoreValue } from "../model/value";

/** The last row of the rectangle holding authored, calculated (spills included) or
 * generated content, or `top - 1`. Every cell below it in the rectangle is blank. */
export function lastCandidateRow(input: Parameters<typeof readCandidateCell>[0],
  top: number, left: number, bottom: number, right: number, budget: CalculationBudget): number {
  let last = top - 1;
  for (const store of [input.cells, input.calculated, input.generated?.cells ?? null] as CellStore<unknown>[])
    for (const [row] of storedCellCoordinatesInRange(store, top, left, bottom, right, () => budget.charge("maxCellReads", 1))) last = Math.max(last, row);
  return last;
}

export interface CandidateCellLayers {
  readonly cells: CellStore<AuthoredCell>;
  readonly calculated: CellStore<CalculatedCell>;
  readonly generated?: Immutable<GeneratedSheet>;
}

/** One value precedence policy for domain cells and primitive snapshot facts. */
export function selectCandidateCellLayer(generated: boolean, regions: Immutable<GeneratedSheet>["regions"] | undefined,
  row: number, col: number, budget: CalculationBudget, contentKind: unknown, calculated: boolean, spill: boolean) {
  if (generated) return "generated";
  for (const region of regions ?? []) {
    budget.charge("maxDependencyEdges", 1);
    if (isCoordInBounds(normalizeBounds(region.range), {row, col})) return "regionBlank";
  }
  if (contentKind === "formula" && !calculated) throw new Error("Cell formula has no candidate calculation result.");
  if (!contentKind && !calculated) return "absent";
  if (calculated && (contentKind === "formula" || spill || !contentKind)) return "calculated";
  return contentKind === "literal" ? "literal" : "blank";
}

/** Read one captured sheet's content layers. Returned domain objects are
 * detached; neither a caller nor a domain evaluator can mutate the candidate.
 * Authored presentation/annotations survive generated content ownership. */
export function readCandidateCell(input: CandidateCellLayers, row: number, col: number, budget: CalculationBudget): CellData | undefined {
  if (![row, col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER))
    throw new TypeError("Invalid candidate cell coordinate.");
  budget.charge("maxCellReads", 1);
  const authored = readStoredCell<AuthoredCell>(input.cells, row, col);
  const metadata = authored.present ? (() => {
    const {content: _content, ...rest} = authored.value;
    return detachData<Omit<AuthoredCell, "content">>(rest);
  })() : {};
  const generated = readStoredCell<GeneratedCell>(input.generated?.cells ?? null, row, col);
  const calculated = readStoredCell<CalculatedCell>(input.calculated, row, col);
  const content = authored.present ? authored.value.content : undefined;
  const layer = selectCandidateCellLayer(generated.present, input.generated?.regions, row, col, budget,
    content?.kind, calculated.present, calculated.present && calculated.value.spill !== undefined);
  if (layer === "generated" && generated.present) return {...metadata, input: "", value: restoreValue(generated.value.value),
    ...(generated.value.displayFormat === undefined && generated.value.indentLevel === undefined ? {} : {format: {...metadata.format,
      ...(generated.value.displayFormat === undefined ? {} : {displayFormat: generated.value.displayFormat}),
      ...(generated.value.indentLevel === undefined ? {} : {indent: generated.value.indentLevel})}}),
    ...(generated.value.source === undefined ? {} : {source: detachData(generated.value.source)})};
  if (layer === "regionBlank") return {...metadata, input: "", value: null};
  if (layer === "absent") return undefined;
  const formula = content?.kind === "formula" || calculated.present && calculated.value.spill !== undefined;
  return {...metadata, input: content?.kind === "formula" ? content.formula : content?.input ?? "",
    value: restoreValue(layer === "calculated" && calculated.present ? calculated.value.value : layer === "literal" && content?.kind === "literal" ? content.value : null),
    ...(layer === "literal" && content?.kind === "literal" && content.runs ? {richText: detachData(content.runs)} : {}),
    ...(formula ? {source: {kind: "formula" as const}} : content?.kind === "literal" && content.source ? {source: detachData(content.source)} : {}),
    ...(calculated.present && calculated.value.hyperlinkTarget !== undefined ? {formulaHyperlinkTarget:calculated.value.hyperlinkTarget} : {}),
    ...(calculated.present && calculated.value.spill ? {spill: detachData(calculated.value.spill)} : {})};
}

/** Calculation-domain consumers need values and formatting, not navigation or
 * discussion metadata. Keep runtime annotation contracts out of shared libraries. */
export function readCandidateDomainCell(input: Parameters<typeof readCandidateCell>[0], row: number, col: number,
  budget: CalculationBudget): Omit<CellData, "hyperlink" | "formulaHyperlinkTarget" | "note" | "commentThread"> | undefined {
  const cell = readCandidateCell(input, row, col, budget);
  if (!cell) return undefined;
  const {hyperlink: _link, formulaHyperlinkTarget:_formulaLink, note: _note, commentThread: _thread, ...domain} = cell;
  return domain;
}
