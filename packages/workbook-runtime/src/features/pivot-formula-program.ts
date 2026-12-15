import {isCellCoordinate} from "@msheet/core/cell-address";
import { projectStructuralPivotFormulaCoordinate } from "./structural-pivot-formula-coordinate";
import { decodeDocumentFormulaMove } from "./document-formula-move";
import type { GeneratedReferenceRegion } from "../model/generated-reference-region";
import { decodeDocumentGeneratedReferenceRegions } from "./document-generated-reference-regions";
import { rewriteStructuralGeneratedFormulaReferences } from "./structural-generated-formula-references";
import { transformFormulaBindingReferences } from "./formula-binding-reference-transform";
import { readStructuralFormulaBinding } from "./structural-formula-bindings";
import type { RuleReferenceTransform } from "../model/rule-formula-binding";
import type { CellCoord } from "@msheet/core/types";
import { translateFormulaReferences, type FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { AxisSplice } from "../internal/axis-splice";
import { CellShift } from "../internal/cell-shift";
import { rewriteCellShiftFormulaReferences } from "./cell-shift-formula-references";
import { projectCellShiftPivotFormulaCoordinate } from "./cell-shift-pivot-formula-coordinate";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { PivotFormulaProgram } from "../model/pivot-formula-program";
import { projectStructuralPivotAnchor } from "./structural-pivot-anchors";
import { projectStructuralPivotFormulaInstance } from "./structural-pivot-formula-instance";
import { rewriteStructuralFormulaReferences } from "./structural-formula-references";

function validatePoint(point: Immutable<CellCoord>) {
  if (!isCellCoordinate(point.row as number, point.col as number))
    throw new TypeError("Invalid Pivot formula coordinate.");
}
export function createPivotFormulaProgram(basis: PivotFormulaProgram["basis"], budget: CalculationBudget) {
  if (!basis.host.id || !basis.host.name || !basis.formula.startsWith("=") || basis.formula.length < 2)
    throw new TypeError("Invalid Pivot formula basis.");
  validatePoint(basis.formulaAnchor); validatePoint(basis.reportAnchor);
  budget.charge("maxExpressionSteps", basis.formula.length + basis.host.id.length + basis.host.name.length);
  budget.charge("maxMaterializedCells", 1);
  return ownData<PivotFormulaProgram>({basis, transforms: []});
}
export function extendPivotFormulaProgram(program: Immutable<PivotFormulaProgram>, target: {readonly id: string; readonly name: string},
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget, generatedRegions?: readonly GeneratedReferenceRegion[]) {
  if ((axis !== "row" && axis !== "col") || !target.id || !target.name) throw new TypeError("Invalid Pivot formula transform.");
  budget.charge("maxExpressionSteps", target.id.length + target.name.length);
  budget.charge("maxMaterializedCells", program.transforms.length + 2);
  return ownData<PivotFormulaProgram>({...program, transforms: [...program.transforms, {
    kind: "structural", axis, target: {id: target.id, name: target.name},
    ...(generatedRegions === undefined ? {} : {generatedRegions: decodeDocumentGeneratedReferenceRegions(generatedRegions, axis, splice, budget)}),
    splice: {kind: splice.kind, size: splice.size, index: splice.index, count: splice.count},
  }]});
}

export function extendCellShiftPivotFormulaProgram(program: Immutable<PivotFormulaProgram>, target: {readonly id: string; readonly name: string},
  shift: CellShift, budget: CalculationBudget) {
  if (!target.id || !target.name) throw new TypeError("Invalid Pivot formula transform.");
  budget.charge("maxExpressionSteps", target.id.length + target.name.length);
  budget.charge("maxMaterializedCells", program.transforms.length + 2);
  return ownData<PivotFormulaProgram>({...program, transforms: [...program.transforms, {
    kind: "structural", axis: shift.axis, target: {id: target.id, name: target.name},
    lane: {start: shift.orthogonalStart, end: shift.orthogonalEnd},
    splice: {kind: shift.kind, size: shift.size, index: shift.index, count: shift.count},
  }]});
}

/** Resolve one current report offset without expanding the scope population.
 * Instantiate the original template once, then replay reference edits and report
 * movement in order. This does not assign refreshed semantic membership. */
export function readPivotFormulaProgram(program: Immutable<PivotFormulaProgram>, offset: Immutable<CellCoord>, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  validatePoint(offset);
  let reportAnchor = program.basis.reportAnchor;
  let host = program.basis.host;
  let cell = {row: reportAnchor.row + offset.row, col: reportAnchor.col + offset.col};
  validatePoint(cell);
  budget.charge("maxExpressionSteps", program.basis.formula.length);
  let formula = translateFormulaReferences(program.basis.formula, cell.row - program.basis.formulaAnchor.row, cell.col - program.basis.formulaAnchor.col);
  for (const step of program.transforms) {
    budget.charge("maxDependencyEdges", 1);
    if (step.kind === "moveReport") {
      const next = {row: step.anchor.row + offset.row, col: step.anchor.col + offset.col};
      validatePoint(next);
      budget.charge("maxExpressionSteps", formula.length);
      formula = translateFormulaReferences(formula, next.row - cell.row, next.col - cell.col);
      cell = next; reportAnchor = step.anchor; host = step.host;
      continue;
    }
    if (step.kind !== "structural") {
      formula = readStructuralFormulaBinding({range: {start: cell, end: cell},
        basis: {formula, anchor: cell, host, target: host}, transforms: [step]}, cell, budget, registry);
      if (step.kind === "renameSheet" && step.sheetId === host.id) host = {...host, name: step.newName};
      continue;
    }
    if (step.lane) {
      const shift = new CellShift(step.splice.kind, step.axis, step.splice.size, step.splice.index, step.splice.count, step.lane.start, step.lane.end);
      formula = rewriteCellShiftFormulaReferences(formula, host.name, step.target.name, shift, budget);
      if (host.id === step.target.id) reportAnchor = projectCellShiftPivotFormulaCoordinate(reportAnchor, shift);
      cell = {row: reportAnchor.row + offset.row, col: reportAnchor.col + offset.col};
      validatePoint(cell);
      continue;
    }
    const splice = new AxisSplice(step.splice.kind, step.splice.size, step.splice.index, step.splice.count);
    const projected = projectStructuralPivotFormulaInstance({formula, formulaAnchor: cell, reportAnchor, offset,
      host, target: step.target, generatedRegions: step.generatedRegions}, step.axis, splice, budget);
    if (host.id === step.target.id) reportAnchor = projectStructuralPivotAnchor(reportAnchor, step.axis, splice);
    cell = projected.cell; formula = projected.formula;
  }
  budget.charge("maxMaterializedCells", 1);
  return ownData({cell, formula});
}

/** Rule-wide thresholds retain their own coordinate basis across report moves.
 * They are not generated callers: no report offset or measure membership applies.
 * Structural edits rewrite references and move the basis on its current host;
 * a deleted basis survives at the deletion boundary, independently of coverage. */
export function readPivotThresholdFormulaProgram(program: Immutable<PivotFormulaProgram>, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  let cell = program.basis.formulaAnchor, host = program.basis.host, formula = program.basis.formula;
  validatePoint(cell);
  budget.charge("maxExpressionSteps", formula.length);
  for (const step of program.transforms) {
    budget.charge("maxDependencyEdges", 1);
    if (step.kind === "moveReport") {
      // Existing public report movement retains the rule's threshold anchor.
      // Implicit references now resolve on the destination sheet at that basis.
      host = step.host;
    } else if (step.kind === "structural") {
      if (step.lane) {
        const shift = new CellShift(step.splice.kind, step.axis, step.splice.size, step.splice.index, step.splice.count, step.lane.start, step.lane.end);
        formula = rewriteCellShiftFormulaReferences(formula, host.name, step.target.name, shift, budget);
        if (host.id === step.target.id) cell = projectCellShiftPivotFormulaCoordinate(cell, shift, true);
        continue;
      }
      const splice = new AxisSplice(step.splice.kind, step.splice.size, step.splice.index, step.splice.count);
      formula = step.generatedRegions ? rewriteStructuralGeneratedFormulaReferences(formula, host.name, step.target.name, step.generatedRegions, step.axis, splice, budget)
        : rewriteStructuralFormulaReferences(formula, host.name, step.target.name, step.axis, splice, budget);
      if (host.id === step.target.id) {
        cell = projectStructuralPivotFormulaCoordinate(cell, step.axis, splice);
        validatePoint(cell);
      }
    } else {
      formula = readStructuralFormulaBinding({range: {start: cell, end: cell},
        basis: {formula, anchor: cell, host, target: host}, transforms: [step]}, cell, budget, registry);
      if (step.kind === "renameSheet" && step.sheetId === host.id) host = {...host, name: step.newName};
    }
  }
  budget.charge("maxMaterializedCells", 1);
  return ownData({cell, formula});
}

/** Recover the stored rule anchor without parsing its formula vocabulary. */
export function getPivotThresholdFormulaPlacement(program: Immutable<PivotFormulaProgram>, budget: CalculationBudget) {
  let cell = program.basis.formulaAnchor, host = program.basis.host;
  validatePoint(cell);
  for (const step of program.transforms) {
    budget.charge("maxDependencyEdges", 1);
    if (step.kind === "moveReport") host = step.host;
    else if (step.kind === "renameSheet" && step.sheetId === host.id) host = {...host, name: step.newName};
    else if (step.kind === "deleteSheet" && step.sheetId === host.id) throw new TypeError("Cannot retain a Pivot formula on a deleted host.");
    else if (step.kind === "structural" && step.target.id === host.id) {
      if (step.lane) cell = projectCellShiftPivotFormulaCoordinate(cell,
        new CellShift(step.splice.kind, step.axis, step.splice.size, step.splice.index, step.splice.count, step.lane.start, step.lane.end), true);
      else {
        const splice = new AxisSplice(step.splice.kind, step.splice.size, step.splice.index, step.splice.count);
        cell = projectStructuralPivotFormulaCoordinate(cell, step.axis, splice);
      }
      validatePoint(cell);
    }
  }
  budget.charge("maxMaterializedCells", 1);
  return ownData({cell, host});
}

/** Keep lifecycle order relative to structural movement. Deleting the report's
 * own sheet must retire the scoped program at its owner, not retain a tombstone. */
export function transformPivotFormulaReferences(program: Immutable<PivotFormulaProgram>, transform: Immutable<RuleReferenceTransform>, budget: CalculationBudget) {
  if (transform.kind === "deleteSheet" && transform.sheetId === getPivotFormulaProgramPlacement(program, budget).host.id)
    throw new TypeError("Cannot retain a Pivot formula on a deleted host.");
  transformFormulaBindingReferences([], transform, budget);
  budget.charge("maxMaterializedCells", program.transforms.length + 2);
  return ownData<PivotFormulaProgram>({...program, transforms: [...program.transforms, transform]});
}

/** Recover placement without evaluating or allocating formula results. */
export function getPivotFormulaProgramPlacement(program: Immutable<PivotFormulaProgram>, budget: CalculationBudget) {
  let host = program.basis.host, anchor = program.basis.reportAnchor;
  for (const step of program.transforms) {
    budget.charge("maxDependencyEdges", 1);
    if (step.kind === "moveReport") {host = step.host; anchor = step.anchor;}
    else if (step.kind === "renameSheet" && step.sheetId === host.id) host = {...host, name: step.newName};
    else if (step.kind === "deleteSheet" && step.sheetId === host.id) throw new TypeError("Cannot retain a Pivot formula on a deleted host.");
    else if (step.kind === "structural" && step.target.id === host.id)
      anchor = step.lane ? projectCellShiftPivotFormulaCoordinate(anchor,
        new CellShift(step.splice.kind, step.axis, step.splice.size, step.splice.index, step.splice.count, step.lane.start, step.lane.end))
        : projectStructuralPivotAnchor(anchor, step.axis, new AxisSplice(step.splice.kind, step.splice.size, step.splice.index, step.splice.count));
  }
  validatePoint(anchor);
  return ownData({host, anchor});
}

/** Report movement has copy-relative formula semantics, including when its
 * implicit reference sheet changes. Earlier reference tombstones stay broken. */
export function movePivotFormulaProgram(program: Immutable<PivotFormulaProgram>, destination: {
  readonly host: {readonly id: string; readonly name: string}; readonly anchor: Immutable<CellCoord>;
}, budget: CalculationBudget) {
  validatePoint(destination.anchor);
  if (!destination.host.id || !destination.host.name) throw new TypeError("Invalid Pivot formula destination.");
  const current = getPivotFormulaProgramPlacement(program, budget);
  if (current.host.id === destination.host.id && current.host.name === destination.host.name
    && current.anchor.row === destination.anchor.row && current.anchor.col === destination.anchor.col) return program;
  budget.charge("maxExpressionSteps", destination.host.id.length + destination.host.name.length);
  budget.charge("maxMaterializedCells", program.transforms.length + 2);
  return ownData<PivotFormulaProgram>({...program, transforms: [...program.transforms, {
    kind: "moveReport", host: destination.host, anchor: destination.anchor,
  }]});
}

/** Append reference movement while retaining generated callers and threshold
 * anchors. The owner must preflight its applicable formula instances before
 * publishing this history; constructing a program does not evaluate coverage. */
export function movePivotFormulaReferences(program: Immutable<PivotFormulaProgram>,
  transform: Extract<PivotFormulaProgram["transforms"][number], {kind: "move"}>, budget: CalculationBudget) {
  const step = decodeDocumentFormulaMove(transform, budget);
  if (step.relocate) throw new TypeError("A range move cannot relocate a Pivot formula caller.");
  budget.charge("maxMaterializedCells", program.transforms.length + 2);
  return ownData<PivotFormulaProgram>({...program, transforms: [...program.transforms, {...step, relocate: false}]});
}
