import { decodeDocumentFormulaMove } from "./document-formula-move";
import { decodeDocumentGeneratedReferenceRegions } from "./document-generated-reference-regions";
import type { CellCoord } from "@msheet/core/types";
import type { PivotFormulaProgram } from "../model/pivot-formula-program";
import { readDocumentRecord as record } from "../model/document-record";
import { ownData, type Immutable } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { CellShift } from "../internal/cell-shift";
import { projectCellShiftPivotFormulaCoordinate } from "./cell-shift-pivot-formula-coordinate";
import type { CalculationBudget } from "../model/calculation-limits";
import { createPivotFormulaProgram } from "./pivot-formula-program";
import { projectStructuralPivotAnchor } from "./structural-pivot-anchors";
import { decodeDocumentFormulaBinding } from "./document-formula-binding";

function point(input: unknown) {
  const value = record(input, ["row", "col"]);
  if (![value.row, value.col].every(value => typeof value === "number" && Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER))
    throw new TypeError("Invalid Pivot formula coordinate.");
  return {row: value.row as number, col: value.col as number};
}
function host(input: unknown, budget: CalculationBudget) {
  const value = record(input, ["id", "name"]);
  if (typeof value.id !== "string" || !value.id.trim() || typeof value.name !== "string" || !value.name.trim())
    throw new TypeError("Invalid Pivot formula host.");
  budget.charge("maxExpressionSteps", value.id.length + value.name.length);
  return {id: value.id, name: value.name};
}

/** Validate history as plain data and replay its placement against the report
 * owner. Sheet decoding can omit the anchor until reports are reconstructed;
 * document consumer validation must then supply it before runtime construction.
 * Formula scope membership and operand slots are separate contracts. */
export function decodeDocumentPivotFormulaProgram(input: unknown, owner: {
  readonly sheetId: string; readonly sheetName: string; readonly anchor?: Immutable<CellCoord>;
}, budget: CalculationBudget) {
  const value = record(input, ["basis", "transforms"]), rawBasis = record(value.basis, ["formula", "formulaAnchor", "reportAnchor", "host"]);
  if (typeof rawBasis.formula !== "string") throw new TypeError("Invalid Pivot formula basis.");
  const initial = createPivotFormulaProgram({formula: rawBasis.formula, formulaAnchor: point(rawBasis.formulaAnchor),
    reportAnchor: point(rawBasis.reportAnchor), host: host(rawBasis.host, budget)}, budget);
  const steps = value.transforms;
  if (!Array.isArray(steps) || Object.getPrototypeOf(steps) !== Array.prototype) throw new TypeError("Invalid Pivot formula transform list.");
  budget.charge("maxMaterializedCells", steps.length + 1);
  const transforms: PivotFormulaProgram["transforms"][number][] = [];
  let currentHost = initial.basis.host, anchor = initial.basis.reportAnchor;
  for (let i = 0; i < steps.length; i++) {
    budget.charge("maxDependencyEdges", 1);
    const field = Object.getOwnPropertyDescriptor(steps, String(i));
    if (!field || !("value" in field)) throw new TypeError("Invalid Pivot formula transform entry.");
    const kind = Object.getOwnPropertyDescriptor(field.value ?? {}, "kind");
    if (!kind || !("value" in kind)) throw new TypeError("Invalid Pivot formula transform kind.");
    if (kind.value === "moveReport") {
      const step = record(field.value, ["kind", "host", "anchor"]);
      currentHost = host(step.host, budget); anchor = point(step.anchor);
      transforms.push({kind: "moveReport", host: currentHost, anchor});
    } else if (kind.value === "move") {
      const step = decodeDocumentFormulaMove(field.value, budget);
      if (step.relocate) throw new TypeError("A range move cannot relocate a Pivot formula caller.");
      transforms.push({...step, relocate: false});
    } else if (kind.value === "structural") {
      const step = record(field.value, ["kind", "axis", "target", "splice", "generatedRegions", "lane"]), raw = record(step.splice, ["kind", "size", "index", "count"]);
      if ((step.axis !== "row" && step.axis !== "col") || (raw.kind !== "insert" && raw.kind !== "delete")
        || typeof raw.size !== "number" || typeof raw.index !== "number" || typeof raw.count !== "number") throw new TypeError("Invalid Pivot structural formula transform.");
      const target = host(step.target, budget);
      if (step.lane !== undefined) {
        const lane = record(step.lane, ["start", "end"]);
        if (typeof lane.start !== "number" || typeof lane.end !== "number" || step.generatedRegions !== undefined)
          throw new TypeError("Invalid Pivot cell shift formula lane.");
        const shift = new CellShift(raw.kind, step.axis, raw.size, raw.index, raw.count, lane.start, lane.end);
        if (target.id === currentHost.id) {
          if (target.name !== currentHost.name) throw new TypeError("Pivot formula host history mismatch.");
          anchor = projectCellShiftPivotFormulaCoordinate(anchor, shift);
        }
        transforms.push({kind: "structural", axis: shift.axis, target, lane: {start: lane.start, end: lane.end},
          splice: {kind: shift.kind, size: shift.size, index: shift.index, count: shift.count}});
        continue;
      }
      const splice = new AxisSplice(raw.kind, raw.size, raw.index, raw.count);
      if (target.id === currentHost.id) {
        if (target.name !== currentHost.name) throw new TypeError("Pivot formula host history mismatch.");
        anchor = projectStructuralPivotAnchor(anchor, step.axis, splice);
      }
      transforms.push({kind: "structural", axis: step.axis, target,
        ...(step.generatedRegions === undefined ? {} : {generatedRegions: decodeDocumentGeneratedReferenceRegions(step.generatedRegions, step.axis, splice, budget)}), splice: {kind: splice.kind, size: splice.size, index: splice.index, count: splice.count}});
    } else {
      // Reuse the strict lifecycle codec, without inventing coordinate movement.
      const cell = {row: 0, col: 0};
      const decoded = decodeDocumentFormulaBinding({range: {start: cell, end: cell},
        basis: {formula: "=0", anchor: cell, host: currentHost, target: currentHost}, transforms: [field.value]}, currentHost.id, {rows: 1, cols: 1}, budget);
      const step = decoded.transforms[0];
      if (step.kind === "move" || step.kind === "rehost" || step.kind === "structural" || step.kind === "copy" || step.kind === "translate") throw new TypeError("Invalid Pivot formula lifecycle transform.");
      if (step.kind === "renameSheet" && step.sheetId === currentHost.id) {
        if (step.oldName !== currentHost.name) throw new TypeError("Pivot formula host history mismatch.");
        currentHost = {...currentHost, name: step.newName};
      }
      transforms.push(step);
    }
  }
  if (currentHost.id !== owner.sheetId || currentHost.name !== owner.sheetName || (owner.anchor !== undefined && (anchor.row !== owner.anchor.row || anchor.col !== owner.anchor.col)))
    throw new TypeError("Pivot formula placement disagrees with its owner.");
  return ownData<PivotFormulaProgram>({basis: initial.basis, transforms});
}
