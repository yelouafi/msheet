import {validationFormulaBasis} from "@msheet/workbook-runtime";
import {normalizeDataValidationRule, isValidDataValidationLiteralOperandValue} from "@msheet/data-validation";
import {normalizeBounds} from "@msheet/core/bounds";
import {ownData} from "@msheet/core/owned-data";
import {numericToApproxNumber, parseNumericInputWithSeparators} from "@msheet/core/numeric";
import {parseTemporalInput} from "@msheet/core/temporal";
import {isFormulaInput} from "@msheet/formula-language";
import type {DataValidationCondition, DataValidationNumericMode, DataValidationOperand} from "@msheet/core/types";
import type {DataValidationCommand} from "./data-validation-types";
import type {WorkbookSessionSnapshot} from "./workbook-session";
import {getWorkbookDataValidationReadModel, workbookDataValidationTargetOrigin} from "./workbook-data-validation";

export type WorkbookDataValidationDraft = Extract<DataValidationCommand,
  {kind: "applyListRule" | "applyCheckboxRule" | "applyNumericRule" | "applyCustomFormulaRule"}>;

export function parseWorkbookDataValidationOperand(snapshot: WorkbookSessionSnapshot, input: number | string | undefined,
  mode: DataValidationNumericMode): DataValidationOperand | null {
  const literal = (value: number): DataValidationOperand | null => isValidDataValidationLiteralOperandValue(value, mode)
    ? {kind: "literal", value} : null;
  if (typeof input === "number") return literal(input);
  if (typeof input !== "string") return null;
  if (isFormulaInput(input)) {
    const formula = snapshot.workbook.conditionalFormatFormulaInput(input).canonical;
    return formula ? {kind: "formula", formula} : null;
  }
  if (mode === "textLength") return /^[+-]?\d+$/.test(input.trim()) ? literal(Number(input.trim())) : null;
  const settings = snapshot.workbook.settings;
  if (mode === "date" || mode === "time") {
    const temporal = parseTemporalInput(input, settings.locale, settings.dateOrderPreference, {grammar: "input", decimalSeparator: settings.decimalSeparator});
    if (temporal?.kind === mode) return literal(temporal.serialNumber);
  }
  const numeric = parseNumericInputWithSeparators(input, settings);
  return numeric === null ? null : literal(numericToApproxNumber(numeric));
}

/** Applying a dialog draft replaces only its selected coverage in one history
 * entry. Other portions of existing rules retain their identity and bindings. */
export function createWorkbookDataValidationDraftCommand(snapshot: WorkbookSessionSnapshot, draft: WorkbookDataValidationDraft) {
  const model = getWorkbookDataValidationReadModel(snapshot);
  const ranges = (draft.ranges ?? model.ranges).map(range => ({start: {...range.start}, end: {...range.end}}));
  let condition: DataValidationCondition;
  if (draft.kind === "applyListRule") condition = {kind: "list", source: draft.source ?? {kind: "literal", values: draft.values ?? []},
    ...(draft.source?.kind === "reference" && ranges.length ? {formulaAnchor: workbookDataValidationTargetOrigin(ranges)} : {})};
  else if (draft.kind === "applyCheckboxRule") condition = {kind: "boolean"};
  else if (draft.kind === "applyCustomFormulaRule") {
    if (!isFormulaInput(draft.formula)) return null;
    const formula = snapshot.workbook.conditionalFormatFormulaInput(draft.formula).canonical;
    if (!formula || !ranges.length) return null;
    condition = {kind: "customFormula", formula, formulaAnchor: normalizeBounds(ranges[0]).topLeft};
  } else {
    const operand = parseWorkbookDataValidationOperand(snapshot, draft.operand, draft.mode);
    const two = draft.operator === "between" || draft.operator === "notBetween";
    const operand2 = two ? parseWorkbookDataValidationOperand(snapshot, draft.operand2, draft.mode) : null;
    if (!operand || (two && !operand2)) return null;
    condition = {kind: "number", mode: draft.mode, operator: draft.operator, operand, ...(operand2 ? {operand2} : {})};
  }
  const source = model.activeRule;
  // An unchanged formula shown by the editor retains its authored coordinate
  // basis. Newly typed formulas use the new selection's origin.
  if (source && condition.kind === "list" && condition.source.kind === "reference"
    && source.condition.kind === "list" && source.condition.source.kind === "reference") {
    const atTarget = snapshot.workbook.validationListFormulaAt(model.sheetId, source.id, workbookDataValidationTargetOrigin(ranges));
    // The editor returns the retained source object for unchanged displayed text,
    // including broken formulas that cannot be parsed. Other drafts are text at T.
    if ((draft.kind === "applyListRule" && draft.source === source.condition.source) || condition.source.formula === atTarget)
      condition = source.condition as DataValidationCondition;
  } else if (source && condition.kind === source.condition.kind) {
    const basis = validationFormulaBasis(condition), previous = validationFormulaBasis(source.condition);
    if (basis.anchored && basis.slots.length === previous.slots.length
      && basis.slots.every((slot, index) => slot.id === previous.slots[index].id && slot.formula === previous.slots[index].formula))
      condition = {...basis.rebuild(undefined, previous.anchor)} as DataValidationCondition;
  }
  const rule = normalizeDataValidationRule({ranges, condition, allowBlank: draft.allowBlank, invalidBehavior: draft.invalidBehavior,
    inputMessage: draft.inputMessage, errorMessage: draft.errorMessage,
    ...(draft.kind === "applyCheckboxRule" ? {presentation: {kind: "checkbox" as const}} : {})});
  if (!rule) return null;
  const {id: _id, ...definition} = rule;
  return ownData({kind: "dataValidation.apply" as const, sheetId: model.sheetId, definition,
    ...(source ? {sourceRuleId: source.id} : {})});
}
