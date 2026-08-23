import { ErrorType } from "@msheet/core/errors";
import type { CellCoord, CellRange } from "@msheet/core/types";
import { SpreadsheetEngine } from "@msheet/workbook";
import { SpreadsheetSession } from "../../SpreadsheetSession";

export type StructuralAxis = "column" | "row";

export const STRUCTURAL_AXES = ["row", "column"] as const;

export interface StructuralReferenceProjection {
  conditionalFormat: unknown;
  dataValidation: unknown;
  formula: string | undefined;
  merges: Array<{ end: CellCoord; start: CellCoord }>;
  namedRange: {
    end: CellCoord | undefined;
    referenceError: ErrorType | null;
    sheetId: string | undefined;
    start: CellCoord | undefined;
  };
}

export interface StructuralReferenceScenario {
  axis: StructuralAxis;
  baseline: StructuralReferenceProjection;
  capture: () => StructuralReferenceProjection;
  deleteInsertedLane: () => boolean;
  engine: SpreadsheetEngine;
  expectedShifted: StructuralReferenceProjection;
  insertLane: () => boolean;
  session: SpreadsheetSession;
  sheetId: string;
}

export interface StructuralInvalidationScenario {
  axis: StructuralAxis;
  baseline: StructuralReferenceProjection;
  capture: () => StructuralReferenceProjection;
  deleteTarget: () => boolean;
  engine: SpreadsheetEngine;
  session: SpreadsheetSession;
  sheetId: string;
}

export function createStructuralTranslationScenario(
  axis: StructuralAxis,
): StructuralReferenceScenario {
  const { engine, session, sheetId } = createHarness();
  if (axis === "row") {
    setNumberRange(engine, sheetId, { start: { row: 3, col: 4 }, end: { row: 4, col: 4 } });
    engine.setCellInput(sheetId, 0, 0, "=SUM(E4:E5)");
    defineReferenceArtifacts(engine, sheetId, {
      conditionalFormula: "=$E4>0",
      conditionalRange: range(3, 1, 4, 1),
      mergeRange: range(6, 5, 7, 6),
      namedRange: range(3, 4, 4, 4),
      validationRange: range(3, 2, 4, 2),
      validationSource: range(3, 4, 4, 4),
    });
    session.selection.setActiveCell({ row: 1, col: 9 });
  } else {
    setNumberRange(engine, sheetId, { start: { row: 3, col: 3 }, end: { row: 3, col: 4 } });
    engine.setCellInput(sheetId, 0, 0, "=SUM(D4:E4)");
    defineReferenceArtifacts(engine, sheetId, {
      conditionalFormula: "=D$4>0",
      conditionalRange: range(4, 3, 4, 4),
      mergeRange: range(6, 6, 7, 7),
      namedRange: range(3, 3, 3, 4),
      validationRange: range(5, 3, 5, 4),
      validationSource: range(3, 3, 3, 4),
    });
    session.selection.setActiveCell({ row: 9, col: 1 });
  }

  const capture = () => captureStructuralReferences(engine, sheetId);
  const baseline = capture();
  const expectedShifted = axis === "row"
    ? projectExpected({
        conditionalFormula: "=$E5>0",
        conditionalRange: range(4, 1, 5, 1),
        formula: "=SUM(E5:E6)",
        mergeRange: range(7, 5, 8, 6),
        namedRange: range(4, 4, 5, 4),
        sheetId,
        validationRange: range(4, 2, 5, 2),
        validationSource: range(4, 4, 5, 4),
      })
    : projectExpected({
        conditionalFormula: "=E$4>0",
        conditionalRange: range(4, 4, 4, 5),
        formula: "=SUM(E4:F4)",
        mergeRange: range(6, 7, 7, 8),
        namedRange: range(3, 4, 3, 5),
        sheetId,
        validationRange: range(5, 4, 5, 5),
        validationSource: range(3, 4, 3, 5),
      });

  return {
    axis,
    baseline,
    capture,
    deleteInsertedLane: () => session.structural.dispatch({
      kind: axis === "row" ? "deleteRows" : "deleteColumns",
    }),
    engine,
    expectedShifted,
    insertLane: () => session.structural.dispatch({
      kind: axis === "row" ? "insertRowsAbove" : "insertColumnsLeft",
    }),
    session,
    sheetId,
  };
}

export function createStructuralInvalidationScenario(
  axis: StructuralAxis,
): StructuralInvalidationScenario {
  const { engine, session, sheetId } = createHarness();
  if (axis === "row") {
    setNumberRange(engine, sheetId, range(3, 4, 4, 4));
    engine.setCellInput(sheetId, 0, 0, "=SUM(E4:E5)");
    defineReferenceArtifacts(engine, sheetId, {
      conditionalFormula: "=SUM($E$4:$E$5)>0",
      conditionalRange: range(0, 1, 1, 1),
      mergeRange: range(3, 5, 4, 6),
      namedRange: range(3, 4, 4, 4),
      validationRange: range(0, 2, 1, 2),
      validationSource: range(3, 4, 4, 4),
    });
    session.selection.setRange({ row: 3, col: 9 }, { row: 4, col: 9 });
  } else {
    setNumberRange(engine, sheetId, range(3, 3, 3, 4));
    engine.setCellInput(sheetId, 0, 0, "=SUM(D4:E4)");
    defineReferenceArtifacts(engine, sheetId, {
      conditionalFormula: "=SUM($D$4:$E$4)>0",
      conditionalRange: range(1, 0, 2, 0),
      mergeRange: range(5, 3, 6, 4),
      namedRange: range(3, 3, 3, 4),
      validationRange: range(1, 1, 2, 1),
      validationSource: range(3, 3, 3, 4),
    });
    session.selection.setRange({ row: 9, col: 3 }, { row: 9, col: 4 });
  }

  const capture = () => captureStructuralReferences(engine, sheetId);
  return {
    axis,
    baseline: capture(),
    capture,
    deleteTarget: () => session.structural.dispatch({
      kind: axis === "row" ? "deleteRows" : "deleteColumns",
    }),
    engine,
    session,
    sheetId,
  };
}

export function createSheetRenameReferenceScenario() {
  const { engine, session, sheetId: reportSheetId } = createHarness();
  const sourceSheetId = engine.addSheet();
  engine.renameSheet(sourceSheetId, "Inputs");
  engine.setCellInput(sourceSheetId, 0, 0, "10");
  engine.setCellInput(reportSheetId, 0, 0, "=Inputs!A1");
  engine.defineNamedFormula("CrossSheet", {
    baseSheetId: reportSheetId,
    refersTo: "=Inputs!A1",
  });
  engine.addConditionalFormatRule(reportSheetId, {
    condition: { type: "formula", formula: "=Inputs!A1>0" },
    format: { bgColor: "#abcdef" },
    ranges: [range(1, 0, 1, 0)],
  });
  engine.addCustomFormulaDataValidationRule(reportSheetId, {
    allowBlank: false,
    formula: "=Inputs!A1>0",
    ranges: [range(2, 0, 2, 0)],
  });
  engine.defineNamedRange("InputCell", {
    end: { row: 0, col: 0 },
    sheetId: sourceSheetId,
    start: { row: 0, col: 0 },
  });
  engine.mergeRange(sourceSheetId, {
    bottomRight: { row: 2, col: 1 },
    topLeft: { row: 1, col: 0 },
  });

  const capture = () => ({
    conditionalFormula: structuredClone(
      getConditionalRule(engine, reportSheetId)?.condition,
    ),
    dataValidation: structuredClone(
      engine.createDocumentSnapshot().sheets[reportSheetId]
        ?.dataValidationRules?.[0]?.condition,
    ),
    formula: engine.getCellData(reportSheetId, 0, 0)?.input,
    merge: captureMerges(engine, sourceSheetId),
    namedFormula: engine.getNamedRange("CrossSheet")?.refersTo,
    namedRange: projectNamedRange(engine, "InputCell"),
    sheetName: engine.getSheet(sourceSheetId)?.name,
  });

  return {
    baseline: capture(),
    capture,
    engine,
    expectedRenamed: {
      conditionalFormula: { type: "formula", formula: "='Input Data'!A1>0" },
      dataValidation: {
        formula: "='Input Data'!A1>0",
        formulaAnchor: { row: 2, col: 0 },
        kind: "customFormula",
      },
      formula: "='Input Data'!A1",
      merge: [{ start: { row: 1, col: 0 }, end: { row: 2, col: 1 } }],
      namedFormula: "='Input Data'!A1",
      namedRange: {
        end: { row: 0, col: 0 },
        referenceError: null,
        sheetId: sourceSheetId,
        start: { row: 0, col: 0 },
      },
      sheetName: "Input Data",
    },
    rename: () => session.sheets.renameSheet(sourceSheetId, "Input Data"),
    session,
  };
}

export function captureStructuralReferences(
  engine: SpreadsheetEngine,
  sheetId: string,
): StructuralReferenceProjection {
  const rule = getConditionalRule(engine, sheetId);
  const validation = engine.createDocumentSnapshot()
    .sheets[sheetId]?.dataValidationRules?.[0];
  return {
    conditionalFormat: rule
      ? { condition: structuredClone(rule.condition), ranges: structuredClone(rule.ranges) }
      : null,
    dataValidation: validation
      ? { condition: structuredClone(validation.condition), ranges: structuredClone(validation.ranges) }
      : null,
    formula: engine.getCellData(sheetId, 0, 0)?.input,
    merges: captureMerges(engine, sheetId),
    namedRange: projectNamedRange(engine, "Tracked"),
  };
}

function createHarness() {
  const engine = new SpreadsheetEngine({ cols: 16, persistence: null, rows: 20 });
  const session = new SpreadsheetSession(engine);
  return { engine, session, sheetId: session.getState().activeSheetId };
}

function defineReferenceArtifacts(
  engine: SpreadsheetEngine,
  sheetId: string,
  options: {
    conditionalFormula: string;
    conditionalRange: CellRange;
    mergeRange: CellRange;
    namedRange: CellRange;
    validationRange: CellRange;
    validationSource: CellRange;
  },
): void {
  engine.defineNamedRange("Tracked", { sheetId, ...options.namedRange });
  engine.addConditionalFormatRule(sheetId, {
    condition: { type: "formula", formula: options.conditionalFormula },
    format: { bgColor: "#abcdef" },
    ranges: [options.conditionalRange],
  });
  engine.addListDataValidationRule(sheetId, {
    ranges: [options.validationRange],
    source: { kind: "range", range: options.validationSource, sheetId },
  });
  engine.mergeRange(sheetId, {
    bottomRight: options.mergeRange.end,
    topLeft: options.mergeRange.start,
  });
}

function projectExpected(options: {
  conditionalFormula: string;
  conditionalRange: CellRange;
  formula: string;
  mergeRange: CellRange;
  namedRange: CellRange;
  sheetId: string;
  validationRange: CellRange;
  validationSource: CellRange;
}): StructuralReferenceProjection {
  return {
    conditionalFormat: {
      condition: { type: "formula", formula: options.conditionalFormula },
      ranges: [options.conditionalRange],
    },
    dataValidation: {
      condition: {
        kind: "list",
        source: { kind: "range", range: options.validationSource, sheetId: options.sheetId },
      },
      ranges: [options.validationRange],
    },
    formula: options.formula,
    merges: [{ start: options.mergeRange.start, end: options.mergeRange.end }],
    namedRange: {
      end: options.namedRange.end,
      referenceError: null,
      sheetId: options.sheetId,
      start: options.namedRange.start,
    },
  };
}

function projectNamedRange(engine: SpreadsheetEngine, name: string) {
  const namedRange = engine.getNamedRange(name);
  return {
    end: namedRange?.end,
    referenceError: namedRange?.referenceError === ErrorType.REF
      ? ErrorType.REF
      : null,
    sheetId: namedRange?.sheetId,
    start: namedRange?.start,
  };
}

function getConditionalRule(engine: SpreadsheetEngine, sheetId: string) {
  return engine.createDocumentSnapshot().sheets[sheetId]?.conditionalFormats?.[0];
}

function captureMerges(engine: SpreadsheetEngine, sheetId: string) {
  return Object.values(engine.createDocumentSnapshot().sheets[sheetId]?.merges ?? {})
    .map((merge) => ({ start: { ...merge.start }, end: { ...merge.end } }))
    .sort((left, right) => (
      left.start.row - right.start.row || left.start.col - right.start.col
    ));
}

function setNumberRange(
  engine: SpreadsheetEngine,
  sheetId: string,
  target: CellRange,
): void {
  let value = 1;
  for (let row = target.start.row; row <= target.end.row; row += 1) {
    for (let col = target.start.col; col <= target.end.col; col += 1) {
      engine.setCellInput(sheetId, row, col, String(value));
      value += 1;
    }
  }
}

function range(
  startRow: number,
  startCol: number,
  endRow: number,
  endCol: number,
): CellRange {
  return {
    start: { row: startRow, col: startCol },
    end: { row: endRow, col: endCol },
  };
}
