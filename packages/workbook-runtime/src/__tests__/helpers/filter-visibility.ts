import {prepareFilterVisibility as deriveVisibility} from "../../features/filter-visibility";
import {createCandidateFormatReader} from "../../create-candidate-format-reader";
import {createEmptyWorkbook} from "../../model/create-workbook";
import {createFormulaEnvironment} from "../../formula-environment";
import {concreteEffectiveFormat} from "../../model/resolved-format";
import type {AuthoredSheet, AuthoredTable} from "../../model/workbook";
import type {Immutable} from "../../internal/owned-data";

/** Feature tests compose the same candidate reader as command finalization. */
export function prepareFilterVisibility(input: Omit<Parameters<typeof deriveVisibility>[0], "readEffectiveFormat" | "sheet" | "tables"> & {sheet: Immutable<AuthoredSheet>; tables: readonly Immutable<AuthoredTable>[]}, budget: Parameters<typeof deriveVisibility>[1]) {
  const base = createEmptyWorkbook();
  const reader = createCandidateFormatReader({...base, document: {...base.document, sheets: {[input.sheet.id]: input.sheet}, sheetOrder: [input.sheet.id],
    tables: Object.fromEntries(input.tables.map(table => [table.id, table]))},
    calculation: {...base.calculation, cells: {[input.sheet.id]: input.calculated}}}, createFormulaEnvironment([]), budget);
  return deriveVisibility({...input, readEffectiveFormat: (row, col) => concreteEffectiveFormat(reader.read(input.sheet.id, {row, col}))}, budget);
}
