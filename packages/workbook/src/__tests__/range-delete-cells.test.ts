import { describe, expect, expectTypeOf, it, vi } from "vitest";
import { FORMULA_FUNCTION_PACKS as FULL_PRESET_FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import {
  createPivotRangeSource,
  SpreadsheetEngine as PublicSpreadsheetEngine,
  type PersistenceAdapter,
  type WorkbookRangeDeleteCellsInput,
} from "../index";
import { WorkbookKernel } from "../WorkbookKernel";
import type { StructuralEdit } from "../structural";
import {
  applyProjectedStructuredReferenceMutationPlan,
  buildStructuredReferenceOwnerIndex,
  type CellShiftDeleteMutationPlan,
} from "../projected-structured-reference-mutation";
import { unwrapCellValue } from "./helpers/cell-values";
import { unsafeGetMutableEngineStateForTest } from "./helpers/unsafe-engine-state";

const SpreadsheetEngine = WorkbookKernel;
type SpreadsheetEngine = WorkbookKernel;

const partialRange = {
  start: { row: 0, col: 0 },
  end: { row: 2, col: 1 },
};
const deleteUp = {
  start: { row: 1, col: 1 },
  end: { row: 1, col: 1 },
};

function expectRejectedAtomically(
  engine: SpreadsheetEngine,
  input: WorkbookRangeDeleteCellsInput,
): void {
  const before = engine.createDocumentSnapshot();
  const revision = engine.getRuntimeRevision();
  const listener = vi.fn();
  engine.subscribe(listener);
  expect(engine.deleteRangeCells(input)).toMatchObject({
    ok: false,
    error: { code: "deleteShiftConflict" },
  });
  expect(engine.createDocumentSnapshot()).toEqual(before);
  expect(engine.getRuntimeRevision()).toBe(revision);
  expect(listener).not.toHaveBeenCalled();
}

function createImplicitMultiTableDeleteFixture(
  persistence: PersistenceAdapter | null = null,
  secondHeaders: readonly string[] = ["First", "Removed", "Last"],
) {
  const engine = new SpreadsheetEngine({ cols: 8, persistence, rows: 8 });
  const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
  const headers = ["First", "Removed", "Last"];
  headers.forEach((input, index) => {
    expect(engine.setCellInput(sheetId, 1, index + 1, input)).toEqual({ ok: true });
  });
  secondHeaders.forEach((input, index) => {
    expect(engine.setCellInput(sheetId, 4, index + 1, input)).toEqual({ ok: true });
  });
  const firstTable = engine.createTableFromRange(sheetId, {
    topLeft: { row: 1, col: 1 },
    bottomRight: { row: 2, col: 3 },
  }, { name: "T" });
  const secondTable = engine.createTableFromRange(sheetId, {
    topLeft: { row: 4, col: 1 },
    bottomRight: { row: 5, col: 3 },
  }, { name: "U" });
  expect(firstTable).not.toBeNull();
  expect(secondTable).not.toBeNull();
  return {
    deleteInput: {
      sheetId,
      range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
      shift: "left",
    } satisfies WorkbookRangeDeleteCellsInput,
    engine,
    firstTable: firstTable!,
    ownerRanges: [
      { start: { row: 2, col: 1 }, end: { row: 2, col: 3 } },
      { start: { row: 5, col: 1 }, end: { row: 5, col: 3 } },
    ],
    secondTable: secondTable!,
    sheetId,
  };
}

function createSideBySideImplicitMultiTableDeleteFixture(
  persistence: PersistenceAdapter | null = null,
  secondHeaders: readonly string[] = ["First", "Removed", "Last"],
) {
  const engine = new SpreadsheetEngine({ cols: 10, persistence, rows: 6 });
  const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
  const headers = ["First", "Removed", "Last"];
  headers.forEach((input, index) => {
    expect(engine.setCellInput(sheetId, 1, index + 1, input)).toEqual({ ok: true });
  });
  secondHeaders.forEach((input, index) => {
    expect(engine.setCellInput(sheetId, 1, index + 5, input)).toEqual({ ok: true });
  });
  const firstTable = engine.createTableFromRange(sheetId, {
    topLeft: { row: 1, col: 1 },
    bottomRight: { row: 2, col: 3 },
  }, { name: "T" });
  const secondTable = engine.createTableFromRange(sheetId, {
    topLeft: { row: 1, col: 5 },
    bottomRight: { row: 2, col: 7 },
  }, { name: "U" });
  expect(firstTable).not.toBeNull();
  expect(secondTable).not.toBeNull();
  return {
    deleteColumnInput: {
      sheetId,
      range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
      shift: "left",
    } satisfies WorkbookRangeDeleteCellsInput,
    deleteTableInput: {
      sheetId,
      range: { start: { row: 1, col: 1 }, end: { row: 2, col: 3 } },
      shift: "left",
    } satisfies WorkbookRangeDeleteCellsInput,
    doomedOwnerRanges: [
      { start: { row: 2, col: 0 }, end: { row: 2, col: 3 } },
      { start: { row: 2, col: 5 }, end: { row: 2, col: 7 } },
    ],
    engine,
    firstTable: firstTable!,
    projectedDoomedOwnerRanges: [
      { start: { row: 2, col: 0 }, end: { row: 2, col: 0 } },
      { start: { row: 2, col: 2 }, end: { row: 2, col: 4 } },
    ],
    secondTable: secondTable!,
    sheetId,
    spanningOwnerRange: {
      start: { row: 2, col: 1 },
      end: { row: 2, col: 7 },
    },
  };
}

function rekeySheet(
  engine: SpreadsheetEngine,
  currentId: string,
  nextId: string,
): void {
  const state = unsafeGetMutableEngineStateForTest(engine);
  const sheet = state.sheets[currentId]!;
  delete state.sheets[currentId];
  sheet.id = nextId;
  state.sheets[nextId] = sheet;
  state.sheetOrder[state.sheetOrder.indexOf(currentId)] = nextId;
}

function rekeyTable(
  engine: SpreadsheetEngine,
  currentId: string,
  nextId: string,
): void {
  const tables = unsafeGetMutableEngineStateForTest(engine).tables;
  const table = tables[currentId]!;
  delete tables[currentId];
  table.id = nextId;
  tables[nextId] = table;
}

describe("Workbook atomic Delete Cells Shift Up/Left", () => {
  it("rejects retained public-state mutation without staling a delete plan", () => {
    const engine = new PublicSpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    ["First", "Removed", "Last"].forEach((input, index) => {
      expect(engine.setCellInput(sheetId, 1, index + 1, input)).toEqual({ ok: true });
    });
    expect(engine.createTableFromRange(sheetId, {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 2, col: 3 },
    }, { name: "T" })).not.toBeNull();
    const ownerSheetId = engine.addSheet();
    const range = { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } };
    expect(engine.setCellInput(ownerSheetId, 0, 0, "=T[Removed]"))
      .toEqual({ ok: true });
    const retainedCells = engine.getState().sheets[ownerSheetId]!.cells;
    const before = engine.createDocumentSnapshot();
    const revision = engine.getRuntimeRevision();

    expect(engine.canDeleteCells(sheetId, range, "left")).toBe(true);
    expect(() => {
      (retainedCells as unknown as Record<string, unknown>)["0,0"] = {
        input: "=silently discarded",
        value: null,
      };
    }).toThrow(/read-only/);
    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(engine.getRuntimeRevision()).toBe(revision);
    expect(engine.canDeleteCells(sheetId, range, "left")).toBe(true);
    expect(engine.deleteCells(sheetId, range, "left")).toBe(true);
    expect(engine.getCellData(ownerSheetId, 0, 0)?.input).toBe("=#REF!");
  });

  it("creates delete plans only from current state and binds every structural-edit field", () => {
    expectTypeOf<Parameters<WorkbookKernel["createProjectedStructuredReferenceMutationPlan"]>>()
      .toEqualTypeOf<[StructuralEdit]>();

    const kernel = new WorkbookKernel({ cols: 8, persistence: null, rows: 8 });
    const sheetId = kernel.getState().sheetOrder[0]!;
    const edit = kernel.createCellShiftStructuralEdit(
      sheetId,
      { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
      "delete",
      "up",
    )!;
    const plan = kernel.createProjectedStructuredReferenceMutationPlan(edit)!;
    expect(plan.edit).toEqual(edit);
    expect(Object.isFrozen(plan.edit)).toBe(true);
    const foreignKernel = new WorkbookKernel({ cols: 8, persistence: null, rows: 8 });
    expect(foreignKernel.canApplyCellShiftStructuralEdit(edit, plan)).toBe(false);
    expect(foreignKernel.applyCellShiftStructuralEdit(edit, {
      structuredReferencePlan: plan,
    })).toBe(false);

    const mismatches: Array<[string, StructuralEdit]> = [
      ["axis", { ...edit, axis: "column" }],
      ["kind", { ...edit, kind: "insert" }],
      ["start", { ...edit, start: edit.start + 1 }],
      ["count", { ...edit, count: edit.count + 1 }],
      ["limit", { ...edit, limit: edit.limit - 1 }],
      ["target storage key", { ...edit, targetSheetId: `${edit.targetSheetId}-other` }],
      ["target name", { ...edit, targetSheetName: `${edit.targetSheetName} other` }],
      ["orthogonal start", { ...edit, orthogonalStart: edit.orthogonalStart! + 1 }],
      ["orthogonal end", { ...edit, orthogonalEnd: edit.orthogonalEnd! + 1 }],
    ];
    const before = kernel.createDocumentSnapshot();
    const revision = kernel.getRuntimeRevision();
    for (const [field, mismatch] of mismatches) {
      expect(
        kernel.canApplyCellShiftStructuralEdit(mismatch, plan),
        `${field} mismatch preflight`,
      ).toBe(false);
      expect(
        kernel.applyCellShiftStructuralEdit(mismatch, {
          structuredReferencePlan: plan,
        }),
        `${field} mismatch commit`,
      ).toBe(false);
    }
    expect(kernel.createDocumentSnapshot()).toEqual(before);
    expect(kernel.getRuntimeRevision()).toBe(revision);
  });

  it("rejects a stale delete plan without dropping newer workbook state", () => {
    const kernel = new WorkbookKernel({ cols: 8, persistence: null, rows: 8 });
    const sheetId = kernel.getState().sheetOrder[0]!;
    expect(kernel.setCellInput(sheetId, 1, 1, "remove")).toEqual({ ok: true });
    const edit = kernel.createCellShiftStructuralEdit(
      sheetId,
      { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
      "delete",
      "up",
    )!;
    const plan = kernel.createProjectedStructuredReferenceMutationPlan(edit)!;
    const staleSnapshot = kernel.createDocumentSnapshot();

    expect(kernel.setCellInput(sheetId, 0, 7, "newer state")).toEqual({ ok: true });
    const afterNewerMutation = kernel.createDocumentSnapshot();
    const revision = kernel.getRuntimeRevision();
    const legacyCreateWithSnapshot = kernel
      .createProjectedStructuredReferenceMutationPlan.bind(kernel) as unknown as (
        candidateEdit: StructuralEdit,
        ignoredSnapshot: unknown,
      ) => CellShiftDeleteMutationPlan | null;
    const currentPlan = legacyCreateWithSnapshot(edit, staleSnapshot)!;
    expect(currentPlan.beforeDocument.sheets[sheetId]!.cells["0,7"]?.input)
      .toBe("newer state");
    expect(kernel.canApplyCellShiftStructuralEdit(edit, plan)).toBe(false);
    expect(kernel.applyCellShiftStructuralEdit(edit, {
      structuredReferencePlan: plan,
    })).toBe(false);
    expect(kernel.createDocumentSnapshot()).toEqual(afterNewerMutation);
    expect(kernel.getCellData(sheetId, 0, 7)?.input).toBe("newer state");
    expect(kernel.getRuntimeRevision()).toBe(revision);
  });

  it("keeps the exact delete plan immutable through a successful commit", () => {
    const kernel = new WorkbookKernel({ cols: 8, persistence: null, rows: 8 });
    const sheetId = kernel.getState().sheetOrder[0]!;
    ["First", "Removed", "Last"].forEach((input, index) => {
      expect(kernel.setCellInput(sheetId, 1, index + 1, input)).toEqual({ ok: true });
    });
    expect(kernel.createTableFromRange(sheetId, {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 2, col: 3 },
    }, { name: "T" })).not.toBeNull();
    const auditSheetId = kernel.addSheet();
    expect(kernel.setCellInput(auditSheetId, 0, 0, "=T[Removed]"))
      .toEqual({ ok: true });
    expect(kernel.addConditionalFormatRule(auditSheetId, {
      ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
      condition: { type: "formula", formula: "=T[Removed]>0" },
      format: { bold: true },
    })).not.toBeNull();
    expect(kernel.addCustomFormulaDataValidationRule(auditSheetId, {
      ranges: [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }],
      formula: "=T[Removed]>0",
    })).not.toBeNull();
    const input: WorkbookRangeDeleteCellsInput = {
      sheetId,
      range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
      shift: "left",
    };
    const createPlan = kernel.createProjectedStructuredReferenceMutationPlan.bind(kernel);
    let retainedPlan: CellShiftDeleteMutationPlan | null = null;
    let planBefore: CellShiftDeleteMutationPlan | null = null;
    vi.spyOn(kernel, "createProjectedStructuredReferenceMutationPlan")
      .mockImplementation((edit) => {
        retainedPlan = createPlan(edit);
        planBefore = retainedPlan ? structuredClone(retainedPlan) : null;
        return retainedPlan;
      });

    expect(kernel.deleteRangeCells(input)).toEqual({ ok: true, changed: true });
    expect(retainedPlan).not.toBeNull();
    expect(retainedPlan).toEqual(planBefore);
    expect(kernel.getCellData(auditSheetId, 0, 0)?.input).toBe("=#REF!");
    const liveSheet = kernel.getState().sheets[auditSheetId]!;
    const liveConditionalFormat = liveSheet.conditionalFormats![0]!;
    const liveDataValidation = liveSheet.dataValidationRules![0]!;
    expect(liveConditionalFormat.condition.type).toBe("formula");
    expect(liveDataValidation.condition.kind).toBe("customFormula");
    if (liveConditionalFormat.condition.type === "formula") {
      liveConditionalFormat.condition.formula = "=mutated after commit";
    }
    if (liveDataValidation.condition.kind === "customFormula") {
      liveDataValidation.condition.formula = "=mutated after commit";
    }
    expect(retainedPlan).toEqual(planBefore);
  });

  it("keeps the exact delete plan immutable through persistence rollback", () => {
    let fail = false;
    const kernel = new WorkbookKernel({
      cols: 8,
      persistence: {
        load: () => null,
        save: () => {
          if (fail) throw new Error("persist failed");
        },
      },
      rows: 8,
    });
    const sheetId = kernel.getState().sheetOrder[0]!;
    expect(kernel.setCellInput(sheetId, 1, 1, "Removed")).toEqual({ ok: true });
    expect(kernel.setCellInput(sheetId, 2, 1, "1")).toEqual({ ok: true });
    expect(kernel.createTableFromRange(sheetId, {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 2, col: 1 },
    }, { name: "T" })).not.toBeNull();
    const auditSheetId = kernel.addSheet();
    expect(kernel.setCellInput(auditSheetId, 0, 0, "=T[Removed]"))
      .toEqual({ ok: true });
    const input: WorkbookRangeDeleteCellsInput = {
      sheetId,
      range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
      shift: "up",
    };
    const documentBefore = kernel.createDocumentSnapshot();
    const createPlan = kernel.createProjectedStructuredReferenceMutationPlan.bind(kernel);
    let retainedPlan: CellShiftDeleteMutationPlan | null = null;
    let planBefore: CellShiftDeleteMutationPlan | null = null;
    vi.spyOn(kernel, "createProjectedStructuredReferenceMutationPlan")
      .mockImplementation((edit) => {
        retainedPlan = createPlan(edit);
        planBefore = retainedPlan ? structuredClone(retainedPlan) : null;
        return retainedPlan;
      });
    fail = true;

    expect(() => kernel.deleteRangeCells(input)).toThrow("persist failed");
    expect(kernel.createDocumentSnapshot()).toEqual(documentBefore);
    expect(retainedPlan).not.toBeNull();
    expect(retainedPlan).toEqual(planBefore);
  });

  it("passes one projected structured-reference plan through preflight and atomic commit", () => {
    const kernel = new WorkbookKernel({ cols: 6, persistence: null, rows: 6 });
    const sheetId = kernel.getState().sheetOrder[0]!;
    expect(kernel.setCellInput(sheetId, 1, 1, "remove")).toEqual({ ok: true });
    expect(kernel.setCellInput(sheetId, 1, 2, "survive")).toEqual({ ok: true });
    const createPlan = vi.spyOn(kernel, "createProjectedStructuredReferenceMutationPlan");
    const preflight = vi.spyOn(kernel, "canApplyCellShiftStructuralEdit");
    const commit = vi.spyOn(kernel, "applyCellShiftStructuralEdit");
    const range = { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } };

    expect(kernel.canDeleteCells(sheetId, range, "left")).toBe(true);
    const availabilityPlan = createPlan.mock.results[0]?.value;
    createPlan.mockClear();
    preflight.mockClear();
    commit.mockClear();

    expect(kernel.deleteRangeCells({
      sheetId,
      range,
      shift: "left",
    })).toEqual({ ok: true, changed: true });

    expect(createPlan).toHaveBeenCalledOnce();
    const plan = createPlan.mock.results[0]?.value;
    expect(plan).not.toBeNull();
    expect(plan).not.toBe(availabilityPlan);
    expect(preflight.mock.calls.every((call) => call[1] === plan)).toBe(true);
    expect(commit).toHaveBeenCalledWith(
      expect.anything(),
      expect.objectContaining({ structuredReferencePlan: plan }),
    );
  });

  it("preflights surviving table formulas by table storage key when internal IDs diverge", () => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const targetSheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
    const ownerSheetId = engine.addSheet();
    expect(engine.setCellInput(targetSheetId, 1, 1, "remove")).toEqual({ ok: true });
    expect(engine.setCellInput(ownerSheetId, 0, 0, "Owner")).toEqual({ ok: true });
    const ownerTable = engine.createTableFromRange(ownerSheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 0 },
    }, { name: "OwnerTable" })!;
    const ownerStorageKey = ownerTable.id;
    const storedOwner = unsafeGetMutableEngineStateForTest(engine).tables[ownerStorageKey]!;
    storedOwner.id = "divergent-internal-table-id";
    storedOwner.columns[0]!.calculatedFormula = "=SUM(Sheet1!A1:B3)";

    expectRejectedAtomically(engine, {
      sheetId: targetSheetId,
      range: { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
      shift: "up",
    });
  });

  it("preflights duplicate table-column IDs by projected source ordinal", () => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "Removed")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 0, 1, "Survivor")).toEqual({ ok: true });
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, { name: "DuplicateColumnPreflight" })!;
    const columns = unsafeGetMutableEngineStateForTest(engine).tables[table.id]!.columns;
    columns[0]!.id = "duplicate-column-id";
    columns[0]!.calculatedFormula = "=SUM(A1:B3)";
    columns[1]!.id = "duplicate-column-id";

    expect(engine.deleteRangeCells({
      sheetId,
      range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
      shift: "left",
    })).toEqual({ ok: true, changed: true });
    expect(unsafeGetMutableEngineStateForTest(engine).tables[table.id]!.columns).toHaveLength(1);
    expect(unsafeGetMutableEngineStateForTest(engine).tables[table.id]!.columns[0]!.id)
      .toBe("duplicate-column-id");
  });

  it("builds a command-local owner index and visits only indexed structured formulas", () => {
    const kernel = new WorkbookKernel({ cols: 12, persistence: null, rows: 240 });
    const sheetId = kernel.getState().sheetOrder[0]!;
    expect(kernel.setCellInput(sheetId, 1, 1, "First")).toEqual({ ok: true });
    expect(kernel.setCellInput(sheetId, 1, 2, "Removed")).toEqual({ ok: true });
    expect(kernel.setCellInput(sheetId, 1, 3, "Last")).toEqual({ ok: true });
    expect(kernel.createTableFromRange(sheetId, {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 2, col: 3 },
    }, { name: "T" })).not.toBeNull();
    const auditSheetId = kernel.addSheet();
    for (let row = 0; row < 200; row += 1) {
      expect(kernel.setCellInput(auditSheetId, row, 0, `=${row}+1`))
        .toEqual({ ok: true });
    }
    expect(kernel.setCellInput(auditSheetId, 0, 1, "=T[Removed]"))
      .toEqual({ ok: true });
    const edit = kernel.createCellShiftStructuralEdit(
      sheetId,
      { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
      "delete",
      "left",
    )!;
    const first = kernel.createProjectedStructuredReferenceMutationPlan(edit)!;
    expect(first.work).toEqual({
      indexedFormulaOwnersVisited: 1,
      changedFormulaOwners: 1,
      ownerIndexCacheHit: false,
    });
    expect(first.patches).toHaveLength(1);
    expect(buildStructuredReferenceOwnerIndex(first.beforeDocument).owners)
      .toHaveLength(first.work.indexedFormulaOwnersVisited);

    const warm = kernel.createProjectedStructuredReferenceMutationPlan(edit)!;
    expect(warm.work).toEqual({
      indexedFormulaOwnersVisited: 1,
      changedFormulaOwners: 1,
      ownerIndexCacheHit: true,
    });

    expect(kernel.setCellInput(auditSheetId, 1, 1, "=T[Removed]"))
      .toEqual({ ok: true });
    const afterMutation = kernel.createProjectedStructuredReferenceMutationPlan(edit)!;
    expect(afterMutation.work.indexedFormulaOwnersVisited).toBe(2);
    expect(buildStructuredReferenceOwnerIndex(afterMutation.beforeDocument).owners)
      .toHaveLength(afterMutation.work.indexedFormulaOwnersVisited);
  });

  it("bounds repeated delete availability to one planning pass per publication", () => {
    const kernel = new WorkbookKernel({ cols: 12, persistence: null, rows: 500 });
    const sheetId = kernel.getState().sheetOrder[0]!;
    const range = { start: { row: 10, col: 2 }, end: { row: 10, col: 2 } };
    for (let row = 0; row < 400; row += 1) {
      expect(kernel.setCellInput(sheetId, row, 0, `=${row}+1`)).toEqual({ ok: true });
    }
    const createPlan = vi.spyOn(kernel, "createProjectedStructuredReferenceMutationPlan");

    expect(kernel.canDeleteCells(sheetId, range, "left")).toBe(true);
    expect(kernel.canDeleteCells(sheetId, range, "left")).toBe(true);
    expect(createPlan).toHaveBeenCalledTimes(1);
    expect(kernel.deleteCellsAvailabilityCache.size).toBe(1);

    expect(kernel.setCellInput(sheetId, 499, 11, "publish")).toEqual({ ok: true });
    expect(kernel.deleteCellsAvailabilityCache.size).toBe(0);
    expect(kernel.canDeleteCells(sheetId, range, "left")).toBe(true);
    expect(createPlan).toHaveBeenCalledTimes(2);
  });

  it("fails closed when availability planning throws without publishing", () => {
    const kernel = new WorkbookKernel({ cols: 8, persistence: null, rows: 8 });
    const sheetId = kernel.getState().sheetOrder[0]!;
    const before = kernel.createDocumentSnapshot();
    const revision = kernel.getRuntimeRevision();
    const listener = vi.fn();
    kernel.subscribe(listener);
    vi.spyOn(kernel, "createProjectedStructuredReferenceMutationPlan")
      .mockImplementation(() => {
        throw new RangeError("allocation failed");
      });

    expect(kernel.canDeleteCells(
      sheetId,
      { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
      "left",
    )).toBe(false);
    expect(kernel.createDocumentSnapshot()).toEqual(before);
    expect(kernel.getRuntimeRevision()).toBe(revision);
    expect(listener).not.toHaveBeenCalled();
    expect(kernel.deleteCellsAvailabilityCache.size).toBe(0);
  });

  it("applies exact structured-reference patches without enumerating owner collections", () => {
    const kernel = new WorkbookKernel({ cols: 8, persistence: null, rows: 8 });
    const sheetId = kernel.getState().sheetOrder[0]!;
    ["First", "Removed", "Last"].forEach((input, index) => {
      expect(kernel.setCellInput(sheetId, 1, index + 1, input)).toEqual({ ok: true });
    });
    expect(kernel.createTableFromRange(sheetId, {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 2, col: 3 },
    }, { name: "T" })).not.toBeNull();
    const auditSheetId = kernel.addSheet();
    expect(kernel.setCellInput(auditSheetId, 0, 0, "=T[Removed]"))
      .toEqual({ ok: true });
    const edit = kernel.createCellShiftStructuralEdit(
      sheetId,
      { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
      "delete",
      "left",
    )!;
    const plan = kernel.createProjectedStructuredReferenceMutationPlan(edit)!;
    const rejectEnumeration = <Value extends object>(value: Value): Value => new Proxy(
      value,
      { ownKeys: () => { throw new Error("owner collection was enumerated"); } },
    );
    const projectedDocument = {
      ...plan.beforeDocument,
      sheets: rejectEnumeration(plan.structuralProjection.sheets),
      namedRanges: rejectEnumeration(plan.structuralProjection.namedRanges),
      tables: rejectEnumeration(plan.projectedTables),
      sheetObjects: plan.structuralProjection.sheetObjects,
    };

    expect(() => applyProjectedStructuredReferenceMutationPlan(
      projectedDocument,
      plan,
    )).not.toThrow();
    expect(projectedDocument.sheets[auditSheetId]!.cells["0,0"]!.input)
      .toBe("=#REF!");
  });

  it("rebuilds the command-local owner index after an atomic rollback", () => {
    let fail = false;
    const kernel = new WorkbookKernel({
      cols: 8,
      persistence: {
        load: () => null,
        save: () => {
          if (fail) throw new Error("persist failed");
        },
      },
      rows: 8,
    });
    const sheetId = kernel.getState().sheetOrder[0]!;
    expect(kernel.setCellInput(sheetId, 1, 1, "Removed")).toEqual({ ok: true });
    expect(kernel.setCellInput(sheetId, 2, 1, "1")).toEqual({ ok: true });
    expect(kernel.createTableFromRange(sheetId, {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 2, col: 1 },
    }, { name: "T" })).not.toBeNull();
    const auditSheetId = kernel.addSheet();
    expect(kernel.setCellInput(auditSheetId, 0, 0, "=T[Removed]"))
      .toEqual({ ok: true });
    const input = {
      sheetId,
      range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
      shift: "up" as const,
    };
    const edit = kernel.createCellShiftStructuralEdit(
      sheetId,
      input.range,
      "delete",
      input.shift,
    )!;
    const before = kernel.createDocumentSnapshot();
    expect(kernel.canDeleteCells(sheetId, input.range, input.shift)).toBe(true);
    const planned = kernel.createProjectedStructuredReferenceMutationPlan(edit)!;
    fail = true;

    expect(() => kernel.deleteRangeCells(input)).toThrow("persist failed");
    expect(kernel.createDocumentSnapshot()).toEqual(before);

    fail = false;
    const rebuilt = kernel.createProjectedStructuredReferenceMutationPlan(edit)!;
    expect(rebuilt.work).toEqual({
      ...planned.work,
      ownerIndexCacheHit: false,
    });
    expect(buildStructuredReferenceOwnerIndex(rebuilt.beforeDocument).owners)
      .toHaveLength(rebuilt.work.indexedFormulaOwnersVisited);
  });

  it.each(["custom", "numeric"] as const)(
    "preserves %s data-validation anchor translation while invalidating structured references",
    (conditionKind) => {
      const save = vi.fn();
      const fixture = createImplicitMultiTableDeleteFixture({ load: () => null, save });
      const ownerRange = {
        start: { row: 2, col: 2 },
        end: { row: 2, col: 3 },
      };
      const ruleId = conditionKind === "custom"
        ? fixture.engine.addCustomFormulaDataValidationRule(fixture.sheetId, {
            ranges: [ownerRange],
            formula: "=[@Removed]+A1",
            formulaAnchor: { row: 2, col: 2 },
          })
        : fixture.engine.addNumericDataValidationRule(fixture.sheetId, {
            ranges: [ownerRange],
            mode: "wholeNumber",
            operator: "between",
            operand: { kind: "formula", formula: "=[@Removed]+A1" },
            operand2: { kind: "formula", formula: "=[@Removed]+B1" },
            formulaAnchor: { row: 2, col: 2 },
          });
      expect(ruleId).not.toBeNull();
      const revision = fixture.engine.getRuntimeRevision();
      const saveCount = save.mock.calls.length;
      const listener = vi.fn();
      fixture.engine.subscribe(listener);

      expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toEqual({
        ok: true,
        changed: true,
      });

      const rule = fixture.engine.getDataValidationRules(fixture.sheetId).find(
        (candidate) => candidate.id === ruleId,
      );
      expect(rule).toMatchObject({
        ranges: [{ start: { row: 2, col: 2 }, end: { row: 2, col: 2 } }],
      });
      if (conditionKind === "custom") {
        expect(rule?.condition).toEqual({
          kind: "customFormula",
          formula: "=#REF!+B1",
          formulaAnchor: { row: 2, col: 2 },
        });
      } else {
        expect(rule?.condition).toEqual({
          kind: "number",
          mode: "wholeNumber",
          operator: "between",
          operand: { kind: "formula", formula: "=#REF!+B1" },
          operand2: { kind: "formula", formula: "=#REF!+C1" },
          formulaAnchor: { row: 2, col: 2 },
        });
      }
      expect(fixture.engine.getRuntimeRevision()).toBe(revision + 1);
      expect(save).toHaveBeenCalledTimes(saveCount + 1);
      expect(listener).toHaveBeenCalledTimes(1);
    },
  );

  it.each([
    {
      shift: "up",
      range: { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
      removed: { row: 1, col: 1 },
      survivor: { row: 2, col: 1 },
    },
    {
      shift: "left",
      range: { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } },
      removed: { row: 1, col: 1 },
      survivor: { row: 1, col: 2 },
    },
  ] as const)("deletes and shifts $shift with exactly one publication", ({
    shift,
    range,
    removed,
    survivor,
  }) => {
    const save = vi.fn();
    const persistence: PersistenceAdapter = { load: () => null, save };
    const engine = new SpreadsheetEngine({ cols: 8, persistence, rows: 8 });
    const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, removed.row, removed.col, "remove"))
      .toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, survivor.row, survivor.col, "survive"))
      .toEqual({ ok: true });
    const revision = engine.getRuntimeRevision();
    const saveCount = save.mock.calls.length;
    const listener = vi.fn();
    engine.subscribe(listener);

    expect(engine.deleteRangeCells({ sheetId, range, shift })).toEqual({
      ok: true,
      changed: true,
    });
    expect(engine.getCellData(sheetId, removed.row, removed.col)?.input).toBe("survive");
    expect(engine.getCellData(sheetId, survivor.row, survivor.col)).toBeUndefined();
    expect(engine.getRuntimeRevision()).toBe(revision + 1);
    expect(listener).toHaveBeenCalledTimes(1);
    expect(save).toHaveBeenCalledTimes(saveCount + 1);
  });

  it.each(["up", "left"] as const)(
    "invalidates every durable formula owner when shift %s removes a table",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
      const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
      const auditSheetId = engine.addSheet();
      expect(engine.setCellInput(sheetId, 1, 1, "H")).toEqual({ ok: true });
      expect(engine.setCellInput(sheetId, 2, 1, "1")).toEqual({ ok: true });
      const removedTable = engine.createTableFromRange(sheetId, {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 2, col: 1 },
      }, { name: "T" });
      expect(removedTable).not.toBeNull();

      expect(engine.setCellInput(auditSheetId, 0, 0, "=T[H]"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(auditSheetId, 0, 1, "=T[#All]"))
        .toEqual({ ok: true });
      expect(engine.defineNamedFormula("TableFormulaOwner", {
        baseSheetId: auditSheetId,
        refersTo: "=T[H]",
      })).toBe(true);
      const conditionalFormatId = engine.addConditionalFormatRule(auditSheetId, {
        ranges: [{ start: { row: 1, col: 0 }, end: { row: 1, col: 0 } }],
        condition: { type: "formula", formula: "=T[H]>0" },
        format: { bold: true },
      });
      const customValidationId = engine.addCustomFormulaDataValidationRule(auditSheetId, {
        ranges: [{ start: { row: 2, col: 0 }, end: { row: 2, col: 0 } }],
        formula: "=T[H]>0",
      });
      const numericValidationId = engine.addNumericDataValidationRule(auditSheetId, {
        ranges: [{ start: { row: 3, col: 0 }, end: { row: 3, col: 0 } }],
        mode: "wholeNumber",
        operator: "greaterThan",
        operand: { kind: "formula", formula: "=T[H]" },
      });
      expect(conditionalFormatId).not.toBeNull();
      expect(customValidationId).not.toBeNull();
      expect(numericValidationId).not.toBeNull();

      expect(engine.setCellInput(auditSheetId, 0, 2, "Derived"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(auditSheetId, 1, 2, "=T[H]"))
        .toEqual({ ok: true });
      const formulaTable = engine.createTableFromRange(auditSheetId, {
        topLeft: { row: 0, col: 2 },
        bottomRight: { row: 1, col: 2 },
      }, { name: "FormulaOwners" });
      expect(formulaTable).not.toBeNull();
      const formulaOwnerColumn = unsafeGetMutableEngineStateForTest(engine)
        .tables[formulaTable!.id]!.columns[0]!;
      formulaOwnerColumn.calculatedFormula = "=T[H]";
      delete formulaOwnerColumn.calculatedFormulaOverrides;
      formulaOwnerColumn.total = {
        function: "sum",
        customFormula: "=T[H]",
      };

      expect(engine.deleteRangeCells({
        sheetId,
        range: { start: { row: 1, col: 1 }, end: { row: 2, col: 1 } },
        shift,
      })).toEqual({ ok: true, changed: true });

      expect(engine.getTable(removedTable!.id)).toBeUndefined();
      expect(engine.getCellData(auditSheetId, 0, 0)?.input).toBe("=#REF!");
      expect(engine.getCellData(auditSheetId, 0, 1)?.input).toBe("=#REF!");
      expect(engine.getNamedRange("TableFormulaOwner")?.refersTo).toBe("=#REF!");
      expect(engine.getSheet(auditSheetId)?.conditionalFormats?.find(
        (rule) => rule.id === conditionalFormatId,
      )?.condition).toEqual({ type: "formula", formula: "=#REF!>0" });
      expect(engine.getDataValidationRules(auditSheetId).find(
        (rule) => rule.id === customValidationId,
      )?.condition).toMatchObject({
        kind: "customFormula",
        formula: "=#REF!>0",
      });
      expect(engine.getDataValidationRules(auditSheetId).find(
        (rule) => rule.id === numericValidationId,
      )?.condition).toMatchObject({
        kind: "number",
        operand: { kind: "formula", formula: "=#REF!" },
      });
      expect(engine.getTable(formulaTable!.id)?.columns[0]).toMatchObject({
        calculatedFormula: "=#REF!",
        total: { function: "sum", customFormula: "=#REF!" },
      });
    },
  );

  it("rejects an implicit conditional-format formula shared by surviving ranges in different tables", () => {
    const save = vi.fn();
    const fixture = createImplicitMultiTableDeleteFixture({ load: () => null, save });
    const ruleId = fixture.engine.addConditionalFormatRule(fixture.sheetId, {
      ranges: fixture.ownerRanges,
      condition: { type: "formula", formula: "=[@Removed]>0" },
      format: { bold: true },
    });
    expect(ruleId).not.toBeNull();
    const before = fixture.engine.createDocumentSnapshot();
    const revision = fixture.engine.getRuntimeRevision();
    const saveCount = save.mock.calls.length;
    const listener = vi.fn();
    fixture.engine.subscribe(listener);

    expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toMatchObject({
      ok: false,
      error: { code: "deleteShiftConflict" },
    });

    expect(fixture.engine.createDocumentSnapshot()).toEqual(before);
    expect(fixture.engine.getRuntimeRevision()).toBe(revision);
    expect(fixture.engine.getSheet(fixture.sheetId)?.conditionalFormats?.find(
      (rule) => rule.id === ruleId,
    )?.condition).toEqual({ type: "formula", formula: "=[@Removed]>0" });
    expect(fixture.engine.getTable(fixture.firstTable.id)?.columns.map(
      (column) => column.name,
    )).toEqual(["First", "Removed", "Last"]);
    expect(fixture.engine.getTable(fixture.secondTable.id)?.columns.map(
      (column) => column.name,
    )).toEqual(["First", "Removed", "Last"]);
    expect(save).toHaveBeenCalledTimes(saveCount);
    expect(listener).not.toHaveBeenCalled();
  });

  it.each(["conditional-format", "data-validation"] as const)(
    "rewrites a disjoint shared %s formula once when every projected context resolves to #REF!",
    (ownerKind) => {
      const fixture = createImplicitMultiTableDeleteFixture(
        null,
        ["First", "Other", "Last"],
      );
      const ruleId = ownerKind === "conditional-format"
        ? fixture.engine.addConditionalFormatRule(fixture.sheetId, {
            ranges: fixture.ownerRanges,
            condition: { type: "formula", formula: "=[@Removed]>0" },
            format: { bold: true },
          })
        : fixture.engine.addCustomFormulaDataValidationRule(fixture.sheetId, {
            ranges: fixture.ownerRanges,
            formula: "=[@Removed]>0",
          });
      expect(ruleId).not.toBeNull();
      expect(fixture.engine.canDeleteCells(
        fixture.sheetId,
        fixture.deleteInput.range,
        "left",
      )).toBe(true);

      expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toEqual({
        ok: true,
        changed: true,
      });

      if (ownerKind === "conditional-format") {
        expect(fixture.engine.getSheet(fixture.sheetId)?.conditionalFormats?.find(
          (rule) => rule.id === ruleId,
        )?.condition).toEqual({ type: "formula", formula: "=#REF!>0" });
      } else {
        expect(fixture.engine.getDataValidationRules(fixture.sheetId).find(
          (rule) => rule.id === ruleId,
        )?.condition).toMatchObject({ kind: "customFormula", formula: "=#REF!>0" });
      }
      expect(fixture.engine.getTable(fixture.firstTable.id)?.columns.map(
        (column) => column.name,
      )).toEqual(["First", "Last"]);
      expect(fixture.engine.getTable(fixture.secondTable.id)?.columns.map(
        (column) => column.name,
      )).toEqual(["First", "Other", "Last"]);
    },
  );

  it.each(["conditional-format", "data-validation"] as const)(
    "keeps delimiter-bearing %s owner identities distinct across sheets",
    (ownerKind) => {
      const save = vi.fn();
      const fixture = createImplicitMultiTableDeleteFixture({ load: () => null, save });
      const unaffectedSheetId = fixture.engine.addSheet();
      const affectedSheetId = fixture.engine.addSheet();
      const addRule = (sheetId: string, formula: string): string | null => (
        ownerKind === "conditional-format"
          ? fixture.engine.addConditionalFormatRule(sheetId, {
              ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
              condition: { type: "formula", formula },
              format: { bold: true },
            })
          : fixture.engine.addCustomFormulaDataValidationRule(sheetId, {
              ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
              formula,
            })
      );
      const unaffectedRuleId = addRule(unaffectedSheetId, "=1");
      const affectedRuleId = addRule(affectedSheetId, "=T[Removed]>0");
      expect(unaffectedRuleId).not.toBeNull();
      expect(affectedRuleId).not.toBeNull();

      const state = unsafeGetMutableEngineStateForTest(fixture.engine);
      const unaffectedRule = ownerKind === "conditional-format"
        ? state.sheets[unaffectedSheetId]!.conditionalFormats!.find(
            (rule) => rule.id === unaffectedRuleId,
          )!
        : state.sheets[unaffectedSheetId]!.dataValidationRules!.find(
            (rule) => rule.id === unaffectedRuleId,
          )!;
      const affectedRule = ownerKind === "conditional-format"
        ? state.sheets[affectedSheetId]!.conditionalFormats!.find(
            (rule) => rule.id === affectedRuleId,
          )!
        : state.sheets[affectedSheetId]!.dataValidationRules!.find(
            (rule) => rule.id === affectedRuleId,
          )!;
      unaffectedRule.id = "c";
      affectedRule.id = "b:c";
      rekeySheet(fixture.engine, unaffectedSheetId, "a:b");
      rekeySheet(fixture.engine, affectedSheetId, "a");

      const revision = fixture.engine.getRuntimeRevision();
      const saveCount = save.mock.calls.length;
      const listener = vi.fn();
      fixture.engine.subscribe(listener);

      expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toEqual({
        ok: true,
        changed: true,
      });

      if (ownerKind === "conditional-format") {
        expect(fixture.engine.getSheet("a:b")?.conditionalFormats?.find(
          (rule) => rule.id === "c",
        )?.condition).toEqual({ type: "formula", formula: "=1" });
        expect(fixture.engine.getSheet("a")?.conditionalFormats?.find(
          (rule) => rule.id === "b:c",
        )?.condition).toEqual({ type: "formula", formula: "=#REF!>0" });
      } else {
        expect(fixture.engine.getDataValidationRules("a:b").find(
          (rule) => rule.id === "c",
        )?.condition).toMatchObject({ kind: "customFormula", formula: "=1" });
        expect(fixture.engine.getDataValidationRules("a").find(
          (rule) => rule.id === "b:c",
        )?.condition).toMatchObject({ kind: "customFormula", formula: "=#REF!>0" });
      }
      expect(fixture.engine.getRuntimeRevision()).toBe(revision + 1);
      expect(save).toHaveBeenCalledTimes(saveCount + 1);
      expect(listener).toHaveBeenCalledTimes(1);
    },
  );

  it.each([
    ["conditional-format", "unaffected-first"],
    ["conditional-format", "affected-first"],
    ["data-validation", "unaffected-first"],
    ["data-validation", "affected-first"],
  ] as const)(
    "keeps duplicate-ID %s owners distinct with the %s ordering",
    (ownerKind, ordering) => {
      const save = vi.fn();
      const fixture = createImplicitMultiTableDeleteFixture({ load: () => null, save });
      const formulas = ordering === "unaffected-first"
        ? ["=1", "=T[Removed]>0"]
        : ["=T[Removed]>0", "=1"];
      for (let formulaIndex = 0; formulaIndex < formulas.length; formulaIndex += 1) {
        const formula = formulas[formulaIndex]!;
        const ruleId = ownerKind === "conditional-format"
          ? fixture.engine.addConditionalFormatRule(fixture.sheetId, {
              ranges: [{
                start: { row: 0, col: formulaIndex },
                end: { row: 0, col: formulaIndex },
              }],
              condition: { type: "formula", formula },
              format: { bold: true },
            })
          : fixture.engine.addCustomFormulaDataValidationRule(fixture.sheetId, {
              ranges: [{
                start: { row: 0, col: formulaIndex },
                end: { row: 0, col: formulaIndex },
              }],
              formula,
            });
        expect(ruleId).not.toBeNull();
      }
      const rules = ownerKind === "conditional-format"
        ? unsafeGetMutableEngineStateForTest(fixture.engine).sheets[fixture.sheetId]!.conditionalFormats!
        : unsafeGetMutableEngineStateForTest(fixture.engine).sheets[fixture.sheetId]!.dataValidationRules!;
      rules.sort((left, right) => {
        const getFormula = (rule: typeof left): string => (
          "type" in rule.condition
            ? rule.condition.type === "formula" ? rule.condition.formula : ""
            : rule.condition.kind === "customFormula" ? rule.condition.formula : ""
        );
        return formulas.indexOf(getFormula(left)) - formulas.indexOf(getFormula(right));
      });
      rules.forEach((rule) => {
        rule.id = "duplicate-rule-id";
      });
      if (ownerKind === "conditional-format") {
        unsafeGetMutableEngineStateForTest(fixture.engine).sheets[fixture.sheetId]!.conditionalFormats!
          .forEach((rule, index) => {
          rule.priority = index;
        });
      }
      unsafeGetMutableEngineStateForTest(fixture.engine).sheets[fixture.sheetId]!.id = "divergent-internal-sheet-id";
      const saveCount = save.mock.calls.length;
      const revision = fixture.engine.getRuntimeRevision();
      const listener = vi.fn();
      fixture.engine.subscribe(listener);

      expect(fixture.engine.canDeleteCells(
        fixture.sheetId,
        fixture.deleteInput.range,
        "left",
      )).toBe(true);
      expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toEqual({
        ok: true,
        changed: true,
      });

      const projectedRules = ownerKind === "conditional-format"
        ? fixture.engine.getSheet(fixture.sheetId)!.conditionalFormats!
        : fixture.engine.getDataValidationRules(fixture.sheetId);
      expect(projectedRules.map((rule) => rule.id)).toEqual([
        "duplicate-rule-id",
        "duplicate-rule-id",
      ]);
      const projectedFormulas = ownerKind === "conditional-format"
        ? fixture.engine.getSheet(fixture.sheetId)!.conditionalFormats!.map((rule) => (
            rule.condition.type === "formula" ? rule.condition.formula : "unexpected"
          ))
        : fixture.engine.getDataValidationRules(fixture.sheetId).map((rule) => (
            rule.condition.kind === "customFormula" ? rule.condition.formula : "unexpected"
          ));
      expect(projectedFormulas).toEqual(ordering === "unaffected-first"
        ? ["=1", "=#REF!>0"]
        : ["=#REF!>0", "=1"]);
      expect(fixture.engine.getRuntimeRevision()).toBe(revision + 1);
      expect(save).toHaveBeenCalledTimes(saveCount + 1);
      expect(listener).toHaveBeenCalledTimes(1);
    },
  );

  it("patches the canonical conditional-format ordinal after priority sorting", () => {
    const fixture = createImplicitMultiTableDeleteFixture();
    const replacement = fixture.engine.createDocumentSnapshot();
    replacement.sheets[fixture.sheetId]!.conditionalFormats = [
      {
        id: "priority-one",
        ranges: [{
          start: { row: 0, col: 0 },
          end: { row: 0, col: 0 },
        }],
        priority: 1,
        condition: { type: "formula", formula: "=1" },
        format: { bold: true },
      },
      {
        id: "priority-zero",
        ranges: [{
          start: { row: 0, col: 1 },
          end: { row: 0, col: 1 },
        }],
        priority: 0,
        condition: { type: "formula", formula: "=T[Removed]>0" },
        format: { italic: true },
      },
    ];
    unsafeGetMutableEngineStateForTest(fixture.engine)
      .sheets[fixture.sheetId]!.conditionalFormats =
        replacement.sheets[fixture.sheetId]!.conditionalFormats;
    expect(fixture.engine.getSheet(fixture.sheetId)?.conditionalFormats?.map(
      (rule) => rule.condition.type === "formula" ? rule.condition.formula : "unexpected",
    )).toEqual(["=1", "=T[Removed]>0"]);

    expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toEqual({
      ok: true,
      changed: true,
    });

    const projectedRules = fixture.engine.getSheet(fixture.sheetId)!.conditionalFormats!;
    expect(projectedRules.map((rule) => rule.id)).toEqual([
      "priority-zero",
      "priority-one",
    ]);
    expect(projectedRules.map((rule) => rule.priority)).toEqual([0, 1]);
    expect(projectedRules.map((rule) => (
      rule.condition.type === "formula" ? rule.condition.formula : "unexpected"
    ))).toEqual(["=#REF!>0", "=1"]);
  });

  it("indexes normalized CF ordinals across invalid and equal-priority duplicate-ID rules", () => {
    const fixture = createImplicitMultiTableDeleteFixture();
    const replacement = fixture.engine.createDocumentSnapshot();
    replacement.sheets[fixture.sheetId]!.conditionalFormats = [
      {
        id: "duplicate-rule-id",
        ranges: [{
          start: { row: 0, col: 0 },
          end: { row: 0, col: 0 },
        }],
        priority: 0,
        condition: { type: "formula", formula: "=1" },
        format: { bold: true },
      },
      {
        id: " ",
        ranges: [{
          start: { row: 0, col: 1 },
          end: { row: 0, col: 1 },
        }],
        priority: -1,
        condition: { type: "formula", formula: "=1" },
        format: { bold: true },
      },
      {
        id: "duplicate-rule-id",
        ranges: [{
          start: { row: 0, col: 2 },
          end: { row: 0, col: 2 },
        }],
        priority: 0,
        condition: { type: "formula", formula: "=T[Removed]>0" },
        format: { italic: true },
      },
      {
        id: "duplicate-rule-id",
        ranges: [{
          start: { row: 0, col: 3 },
          end: { row: 0, col: 3 },
        }],
        priority: 0,
        condition: { type: "formula", formula: "=2" },
        format: { underline: true },
      },
    ];
    unsafeGetMutableEngineStateForTest(fixture.engine)
      .sheets[fixture.sheetId]!.conditionalFormats =
        replacement.sheets[fixture.sheetId]!.conditionalFormats;

    expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toEqual({
      ok: true,
      changed: true,
    });

    const projectedRules = fixture.engine.getSheet(fixture.sheetId)!.conditionalFormats!;
    expect(projectedRules.map((rule) => rule.id)).toEqual([
      "duplicate-rule-id",
      "duplicate-rule-id",
      "duplicate-rule-id",
    ]);
    expect(projectedRules.map((rule) => rule.priority)).toEqual([0, 1, 2]);
    expect(projectedRules.map((rule) => (
      rule.condition.type === "formula" ? rule.condition.formula : "unexpected"
    ))).toEqual(["=1", "=#REF!>0", "=2"]);
  });

  it("patches canonical CF ordinals on a reordered non-target sheet", () => {
    const fixture = createImplicitMultiTableDeleteFixture();
    const ownerSheetId = fixture.engine.addSheet();
    const replacement = fixture.engine.createDocumentSnapshot();
    replacement.sheets[ownerSheetId]!.conditionalFormats = [
      {
        id: "duplicate-rule-id",
        ranges: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }],
        priority: 1,
        condition: { type: "formula", formula: "=1" },
        format: { bold: true },
      },
      {
        id: " ",
        ranges: [{ start: { row: 0, col: 1 }, end: { row: 0, col: 1 } }],
        priority: -1,
        condition: { type: "formula", formula: "=3" },
        format: { italic: true },
      },
      {
        id: "duplicate-rule-id",
        ranges: [{ start: { row: 0, col: 2 }, end: { row: 0, col: 2 } }],
        priority: 0,
        condition: { type: "formula", formula: "=T[Removed]>0" },
        format: { underline: true },
      },
      {
        id: "duplicate-rule-id",
        ranges: [{ start: { row: 0, col: 3 }, end: { row: 0, col: 3 } }],
        priority: 0,
        condition: { type: "formula", formula: "=2" },
        format: { strikethrough: true },
      },
    ];
    unsafeGetMutableEngineStateForTest(fixture.engine)
      .sheets[ownerSheetId]!.conditionalFormats =
        replacement.sheets[ownerSheetId]!.conditionalFormats;

    expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toEqual({
      ok: true,
      changed: true,
    });

    const projectedRules = fixture.engine.getSheet(ownerSheetId)!.conditionalFormats!;
    expect(projectedRules.map((rule) => rule.id)).toEqual([
      "duplicate-rule-id",
      "duplicate-rule-id",
      "duplicate-rule-id",
    ]);
    expect(projectedRules.map((rule) => rule.priority)).toEqual([0, 1, 2]);
    expect(projectedRules.map((rule) => (
      rule.condition.type === "formula" ? rule.condition.formula : "unexpected"
    ))).toEqual(["=#REF!>0", "=2", "=1"]);
  });

  it("uses sheet storage paths when formula-cell owners have duplicate internal sheet IDs", () => {
    const fixture = createImplicitMultiTableDeleteFixture();
    const unaffectedSheetStorageKey = fixture.engine.addSheet();
    const affectedSheetStorageKey = fixture.engine.addSheet();
    expect(fixture.engine.setCellInput(unaffectedSheetStorageKey, 0, 0, "=1"))
      .toEqual({ ok: true });
    expect(fixture.engine.setCellInput(affectedSheetStorageKey, 0, 0, "=T[Removed]"))
      .toEqual({ ok: true });
    unsafeGetMutableEngineStateForTest(fixture.engine).sheets[unaffectedSheetStorageKey]!.id = "duplicate-sheet-id";
    unsafeGetMutableEngineStateForTest(fixture.engine).sheets[affectedSheetStorageKey]!.id = "duplicate-sheet-id";

    expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toEqual({
      ok: true,
      changed: true,
    });

    expect(unsafeGetMutableEngineStateForTest(fixture.engine).sheets[unaffectedSheetStorageKey]).toMatchObject({
      id: "duplicate-sheet-id",
      cells: { "0,0": { input: "=1" } },
    });
    expect(unsafeGetMutableEngineStateForTest(fixture.engine).sheets[affectedSheetStorageKey]).toMatchObject({
      id: "duplicate-sheet-id",
      cells: { "0,0": { input: "=#REF!" } },
    });
  });

  it.each([
    ["conditional-format", "up"],
    ["conditional-format", "left"],
    ["data-validation", "up"],
    ["data-validation", "left"],
  ] as const)(
    "rejects a divergent-ID partial %s owner for delete-shift %s",
    (ownerKind, shift) => {
      const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
      const sheetStorageKey = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
      const range = shift === "up"
        ? {
            start: { row: 0, col: 0 },
            end: { row: 2, col: 1 },
          }
        : {
            start: { row: 0, col: 0 },
            end: { row: 1, col: 2 },
          };
      if (ownerKind === "conditional-format") {
        expect(engine.addConditionalFormatRule(sheetStorageKey, {
          ranges: [range],
          condition: { type: "formula", formula: "=1" },
          format: { bold: true },
        })).not.toBeNull();
      } else {
        expect(engine.addCustomFormulaDataValidationRule(sheetStorageKey, {
          ranges: [range],
          formula: "=1",
        })).not.toBeNull();
      }
      unsafeGetMutableEngineStateForTest(engine).sheets[sheetStorageKey]!.id = "divergent-internal-sheet-id";
      const input = {
        sheetId: sheetStorageKey,
        range: {
          start: { row: 1, col: 1 },
          end: { row: 1, col: 1 },
        },
        shift,
      } satisfies WorkbookRangeDeleteCellsInput;

      expect(engine.canDeleteCells(sheetStorageKey, input.range, shift)).toBe(false);
      expectRejectedAtomically(engine, input);
    },
  );

  it.each(["up", "left"] as const)(
    "ignores a doomed divergent-ID formula owner during delete-shift %s preflight",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 6, persistence: null, rows: 6 });
      const sheetStorageKey = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
      const formula = shift === "up" ? "=SUM(A1:B3)" : "=SUM(A1:C2)";
      expect(engine.setCellInput(sheetStorageKey, 1, 1, formula)).toEqual({ ok: true });
      unsafeGetMutableEngineStateForTest(engine).sheets[sheetStorageKey]!.id = "divergent-internal-sheet-id";
      const input = {
        sheetId: sheetStorageKey,
        range: {
          start: { row: 1, col: 1 },
          end: { row: 1, col: 1 },
        },
        shift,
      } satisfies WorkbookRangeDeleteCellsInput;

      expect(engine.canDeleteCells(sheetStorageKey, input.range, shift)).toBe(true);
      expect(engine.deleteRangeCells(input)).toEqual({ ok: true, changed: true });
      expect(engine.getCellData(sheetStorageKey, 1, 1)).toBeUndefined();
    },
  );

  it("keeps delimiter-bearing table and column owner identities distinct", () => {
    const save = vi.fn();
    const fixture = createImplicitMultiTableDeleteFixture({ load: () => null, save });
    const ownerSheetId = fixture.engine.addSheet();
    expect(fixture.engine.setCellInput(ownerSheetId, 0, 0, "Unaffected"))
      .toEqual({ ok: true });
    expect(fixture.engine.setCellInput(ownerSheetId, 2, 0, "Affected"))
      .toEqual({ ok: true });
    const unaffectedTable = fixture.engine.createTableFromRange(ownerSheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 0 },
    }, { name: "UnaffectedOwners" })!;
    const affectedTable = fixture.engine.createTableFromRange(ownerSheetId, {
      topLeft: { row: 2, col: 0 },
      bottomRight: { row: 3, col: 0 },
    }, { name: "AffectedOwners" })!;
    const unaffectedColumn = unsafeGetMutableEngineStateForTest(fixture.engine)
      .tables[unaffectedTable.id]!.columns[0]!;
    const affectedColumn = unsafeGetMutableEngineStateForTest(fixture.engine)
      .tables[affectedTable.id]!.columns[0]!;
    unaffectedColumn.id = "c";
    unaffectedColumn.calculatedFormula = "=1";
    unaffectedColumn.total = { function: "sum", customFormula: "=1" };
    affectedColumn.id = "b:c";
    affectedColumn.calculatedFormula = "=T[Removed]";
    affectedColumn.total = { function: "sum", customFormula: "=T[Removed]" };
    rekeyTable(fixture.engine, unaffectedTable.id, "a:b");
    rekeyTable(fixture.engine, affectedTable.id, "a");

    const revision = fixture.engine.getRuntimeRevision();
    const saveCount = save.mock.calls.length;
    const listener = vi.fn();
    fixture.engine.subscribe(listener);

    expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toEqual({
      ok: true,
      changed: true,
    });

    expect(fixture.engine.getTable("a:b")?.columns[0]).toMatchObject({
      id: "c",
      calculatedFormula: "=1",
      total: { function: "sum", customFormula: "=1" },
    });
    expect(fixture.engine.getTable("a")?.columns[0]).toMatchObject({
      id: "b:c",
      calculatedFormula: "=#REF!",
      total: { function: "sum", customFormula: "=#REF!" },
    });
    expect(fixture.engine.getRuntimeRevision()).toBe(revision + 1);
    expect(save).toHaveBeenCalledTimes(saveCount + 1);
    expect(listener).toHaveBeenCalledTimes(1);
  });

  it("uses table storage paths when duplicate table IDs diverge from their record keys", () => {
    const fixture = createImplicitMultiTableDeleteFixture();
    const ownerSheetId = fixture.engine.addSheet();
    expect(fixture.engine.setCellInput(ownerSheetId, 0, 0, "Unaffected"))
      .toEqual({ ok: true });
    expect(fixture.engine.setCellInput(ownerSheetId, 2, 0, "Affected"))
      .toEqual({ ok: true });
    const unaffectedTable = fixture.engine.createTableFromRange(ownerSheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 0 },
    }, { name: "UnaffectedDuplicateTableOwner" })!;
    const affectedTable = fixture.engine.createTableFromRange(ownerSheetId, {
      topLeft: { row: 2, col: 0 },
      bottomRight: { row: 3, col: 0 },
    }, { name: "AffectedDuplicateTableOwner" })!;
    const unaffectedStorageKey = unaffectedTable.id;
    const affectedStorageKey = affectedTable.id;
    const state = unsafeGetMutableEngineStateForTest(fixture.engine);
    const unaffectedOwner = state.tables[unaffectedStorageKey]!;
    const affectedOwner = state.tables[affectedStorageKey]!;
    unaffectedOwner.id = "duplicate-internal-table-id";
    unaffectedOwner.columns[0]!.id = "unaffected-column-id";
    unaffectedOwner.columns[0]!.calculatedFormula = "=1";
    unaffectedOwner.columns[0]!.total = { function: "sum", customFormula: "=1" };
    affectedOwner.id = "duplicate-internal-table-id";
    affectedOwner.columns[0]!.id = "affected-column-id";
    affectedOwner.columns[0]!.calculatedFormula = "=T[Removed]";
    affectedOwner.columns[0]!.total = {
      function: "sum",
      customFormula: "=T[Removed]",
    };

    expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toEqual({
      ok: true,
      changed: true,
    });

    expect(unsafeGetMutableEngineStateForTest(fixture.engine).tables[unaffectedStorageKey]).toMatchObject({
      id: "duplicate-internal-table-id",
      columns: [{
        id: "unaffected-column-id",
        calculatedFormula: "=1",
        total: { function: "sum", customFormula: "=1" },
      }],
    });
    expect(unsafeGetMutableEngineStateForTest(fixture.engine).tables[affectedStorageKey]).toMatchObject({
      id: "duplicate-internal-table-id",
      columns: [{
        id: "affected-column-id",
        calculatedFormula: "=#REF!",
        total: { function: "sum", customFormula: "=#REF!" },
      }],
    });
    expect(Object.keys(unsafeGetMutableEngineStateForTest(fixture.engine).tables)).toEqual(expect.arrayContaining([
      unaffectedStorageKey,
      affectedStorageKey,
    ]));
  });

  it("uses projected column ordinals when one table has duplicate column IDs", () => {
    const fixture = createImplicitMultiTableDeleteFixture();
    const ownerSheetId = fixture.engine.addSheet();
    expect(fixture.engine.setCellInput(ownerSheetId, 0, 0, "Unaffected"))
      .toEqual({ ok: true });
    expect(fixture.engine.setCellInput(ownerSheetId, 0, 1, "Affected"))
      .toEqual({ ok: true });
    const ownerTable = fixture.engine.createTableFromRange(ownerSheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 1, col: 1 },
    }, { name: "DuplicateColumnOwners" })!;
    const columns = unsafeGetMutableEngineStateForTest(fixture.engine).tables[ownerTable.id]!.columns;
    columns[0]!.id = "duplicate-column-id";
    columns[0]!.calculatedFormula = "=1";
    columns[0]!.total = { function: "sum", customFormula: "=1" };
    columns[1]!.id = "duplicate-column-id";
    columns[1]!.calculatedFormula = "=T[Removed]";
    columns[1]!.total = { function: "sum", customFormula: "=T[Removed]" };

    expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toEqual({
      ok: true,
      changed: true,
    });

    expect(unsafeGetMutableEngineStateForTest(fixture.engine).tables[ownerTable.id]!.columns).toMatchObject([
      {
        id: "duplicate-column-id",
        calculatedFormula: "=1",
        total: { function: "sum", customFormula: "=1" },
      },
      {
        id: "duplicate-column-id",
        calculatedFormula: "=#REF!",
        total: { function: "sum", customFormula: "=#REF!" },
      },
    ]);
  });

  it("rejects an implicit custom-validation formula shared by surviving ranges in different tables", () => {
    const save = vi.fn();
    const fixture = createImplicitMultiTableDeleteFixture({ load: () => null, save });
    const ruleId = fixture.engine.addCustomFormulaDataValidationRule(fixture.sheetId, {
      ranges: fixture.ownerRanges,
      formula: "=[@Removed]>0",
    });
    expect(ruleId).not.toBeNull();
    const before = fixture.engine.createDocumentSnapshot();
    const revision = fixture.engine.getRuntimeRevision();
    const saveCount = save.mock.calls.length;
    const listener = vi.fn();
    fixture.engine.subscribe(listener);

    expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toMatchObject({
      ok: false,
      error: { code: "deleteShiftConflict" },
    });

    expect(fixture.engine.createDocumentSnapshot()).toEqual(before);
    expect(fixture.engine.getRuntimeRevision()).toBe(revision);
    expect(fixture.engine.getDataValidationRules(fixture.sheetId).find(
      (rule) => rule.id === ruleId,
    )?.condition).toMatchObject({
      kind: "customFormula",
      formula: "=[@Removed]>0",
    });
    expect(fixture.engine.getTable(fixture.firstTable.id)?.columns.map(
      (column) => column.name,
    )).toEqual(["First", "Removed", "Last"]);
    expect(fixture.engine.getTable(fixture.secondTable.id)?.columns.map(
      (column) => column.name,
    )).toEqual(["First", "Removed", "Last"]);
    expect(save).toHaveBeenCalledTimes(saveCount);
    expect(listener).not.toHaveBeenCalled();
  });

  it("rejects one conditional-format range spanning two projected table contexts", () => {
    const save = vi.fn();
    const fixture = createSideBySideImplicitMultiTableDeleteFixture({
      load: () => null,
      save,
    });
    const ruleId = fixture.engine.addConditionalFormatRule(fixture.sheetId, {
      ranges: [fixture.spanningOwnerRange],
      condition: { type: "formula", formula: "=[@Removed]>0" },
      format: { bold: true },
    });
    expect(ruleId).not.toBeNull();
    const saveCount = save.mock.calls.length;

    expectRejectedAtomically(fixture.engine, fixture.deleteColumnInput);

    expect(fixture.engine.getSheet(fixture.sheetId)?.conditionalFormats?.find(
      (rule) => rule.id === ruleId,
    )).toMatchObject({
      ranges: [fixture.spanningOwnerRange],
      condition: { type: "formula", formula: "=[@Removed]>0" },
    });
    expect(save).toHaveBeenCalledTimes(saveCount);
  });

  it("rejects one data-validation range spanning two projected table contexts", () => {
    const save = vi.fn();
    const fixture = createSideBySideImplicitMultiTableDeleteFixture({
      load: () => null,
      save,
    });
    const ruleId = fixture.engine.addCustomFormulaDataValidationRule(fixture.sheetId, {
      ranges: [fixture.spanningOwnerRange],
      formula: "=[@Removed]>0",
    });
    expect(ruleId).not.toBeNull();
    const saveCount = save.mock.calls.length;

    expectRejectedAtomically(fixture.engine, fixture.deleteColumnInput);

    expect(fixture.engine.getDataValidationRules(fixture.sheetId).find(
      (rule) => rule.id === ruleId,
    )).toMatchObject({
      ranges: [fixture.spanningOwnerRange],
      condition: { kind: "customFormula", formula: "=[@Removed]>0" },
    });
    expect(save).toHaveBeenCalledTimes(saveCount);
  });

  it("rewrites every CF and DV formula slot for one range spanning missing-column and outside-table contexts", () => {
    const fixture = createSideBySideImplicitMultiTableDeleteFixture(
      null,
      ["First", "Other", "Last"],
    );
    const conditionalFormatId = fixture.engine.addConditionalFormatRule(
      fixture.sheetId,
      {
        ranges: [fixture.spanningOwnerRange],
        condition: {
          type: "cellValue",
          operator: "between",
          value: { kind: "formula", formula: "=[@Removed]" },
          value2: { kind: "formula", formula: "=[@Removed]+H2" },
        },
        format: { bold: true },
      },
    );
    const colorScaleId = fixture.engine.addConditionalFormatRule(
      fixture.sheetId,
      {
        ranges: [fixture.spanningOwnerRange],
        condition: {
          type: "colorScale",
          minColor: "#000000",
          min: {
            type: "formula",
            value: { kind: "formula", formula: "=[@Removed]" },
          },
          maxColor: "#ffffff",
          max: {
            type: "formula",
            value: { kind: "formula", formula: "=[@Removed]+H2" },
          },
        },
        format: {},
      },
    );
    const numericValidationId = fixture.engine.addNumericDataValidationRule(
      fixture.sheetId,
      {
        ranges: [fixture.spanningOwnerRange],
        mode: "wholeNumber",
        operator: "between",
        operand: { kind: "formula", formula: "=[@Removed]" },
        operand2: { kind: "formula", formula: "=[@Removed]+H2" },
      },
    );
    expect(conditionalFormatId).not.toBeNull();
    expect(colorScaleId).not.toBeNull();
    expect(numericValidationId).not.toBeNull();

    expect(fixture.engine.deleteRangeCells(fixture.deleteColumnInput)).toEqual({
      ok: true,
      changed: true,
    });

    expect(fixture.engine.getSheet(fixture.sheetId)?.conditionalFormats?.find(
      (rule) => rule.id === conditionalFormatId,
    )?.condition).toMatchObject({
      value: { kind: "formula", formula: "=#REF!" },
      value2: { kind: "formula", formula: "=#REF!+G2" },
    });
    expect(fixture.engine.getSheet(fixture.sheetId)?.conditionalFormats?.find(
      (rule) => rule.id === colorScaleId,
    )?.condition).toMatchObject({
      min: { value: { kind: "formula", formula: "=#REF!" } },
      max: { value: { kind: "formula", formula: "=#REF!+G2" } },
    });
    expect(fixture.engine.getDataValidationRules(fixture.sheetId).find(
      (rule) => rule.id === numericValidationId,
    )?.condition).toMatchObject({
      kind: "number",
      operand: { kind: "formula", formula: "=#REF!" },
      operand2: { kind: "formula", formula: "=#REF!+G2" },
    });
  });

  it("uses fixed cell/table contexts while leaving named implicit references dynamic", () => {
    const fixture = createImplicitMultiTableDeleteFixture();
    expect(fixture.engine.setCellInput(
      fixture.sheetId,
      2,
      1,
      "=[@Removed]+T[Removed]+[@Removed]",
    )).toEqual({ ok: true });
    expect(fixture.engine.setCellInput(
      fixture.sheetId,
      2,
      3,
      "=[@Removed]+T[Removed]",
    )).toEqual({ ok: true });
    expect(fixture.engine.setCellInput(
      fixture.sheetId,
      0,
      0,
      "=[@Removed]+T[Removed]",
    )).toEqual({ ok: true });
    expect(fixture.engine.defineNamedFormula("DynamicImplicit", {
      baseSheetId: fixture.sheetId,
      refersTo: "=[@Removed]+T[Removed]",
    })).toBe(true);
    const survivingColumn = unsafeGetMutableEngineStateForTest(fixture.engine)
      .tables[fixture.firstTable.id]!.columns[2]!;
    survivingColumn.calculatedFormula = "=[@Removed]+T[Removed]";
    delete survivingColumn.calculatedFormulaOverrides;
    survivingColumn.total = {
      function: "sum",
      customFormula: "=[@Removed]+T[Removed]",
    };

    expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toEqual({
      ok: true,
      changed: true,
    });

    expect(fixture.engine.getCellData(fixture.sheetId, 2, 1)?.input)
      .toBe("=#REF!+#REF!+#REF!");
    expect(fixture.engine.getCellData(fixture.sheetId, 0, 0)?.input)
      .toBe("=[@Removed]+#REF!");
    expect(fixture.engine.getNamedRange("DynamicImplicit")?.refersTo)
      .toBe("=[@Removed]+#REF!");
    expect(fixture.engine.getTable(fixture.firstTable.id)?.columns.find(
      (column) => column.id === survivingColumn.id,
    )).toMatchObject({
      calculatedFormula: "=#REF!+#REF!",
      total: { customFormula: "=#REF!+#REF!" },
    });
  });

  it("preserves a conditional-format formula when its affected table context is deleted", () => {
    const fixture = createSideBySideImplicitMultiTableDeleteFixture();
    const ruleId = fixture.engine.addConditionalFormatRule(fixture.sheetId, {
      ranges: fixture.doomedOwnerRanges,
      condition: { type: "formula", formula: "=[@Removed]>0" },
      format: { bold: true },
    });
    expect(ruleId).not.toBeNull();

    expect(fixture.engine.deleteRangeCells(fixture.deleteTableInput)).toEqual({
      ok: true,
      changed: true,
    });

    expect(fixture.engine.getTable(fixture.firstTable.id)).toBeUndefined();
    expect(fixture.engine.getTable(fixture.secondTable.id)?.columns.map(
      (column) => column.name,
    )).toEqual(["First", "Removed", "Last"]);
    expect(fixture.engine.getSheet(fixture.sheetId)?.conditionalFormats?.find(
      (rule) => rule.id === ruleId,
    )).toMatchObject({
      ranges: fixture.projectedDoomedOwnerRanges,
      condition: { type: "formula", formula: "=[@Removed]>0" },
    });
  });

  it("preserves a data-validation formula when its affected table context is deleted", () => {
    const fixture = createSideBySideImplicitMultiTableDeleteFixture();
    const ruleId = fixture.engine.addCustomFormulaDataValidationRule(fixture.sheetId, {
      ranges: fixture.doomedOwnerRanges,
      formula: "=[@Removed]>0",
    });
    expect(ruleId).not.toBeNull();

    expect(fixture.engine.deleteRangeCells(fixture.deleteTableInput)).toEqual({
      ok: true,
      changed: true,
    });

    expect(fixture.engine.getTable(fixture.firstTable.id)).toBeUndefined();
    expect(fixture.engine.getTable(fixture.secondTable.id)?.columns.map(
      (column) => column.name,
    )).toEqual(["First", "Removed", "Last"]);
    expect(fixture.engine.getDataValidationRules(fixture.sheetId).find(
      (rule) => rule.id === ruleId,
    )).toMatchObject({
      ranges: fixture.projectedDoomedOwnerRanges,
      condition: { kind: "customFormula", formula: "=[@Removed]>0" },
    });
  });

  it.each(["conditional-format", "data-validation"] as const)(
    "does not treat a projected-deleted %s owner as a structured-reference conflict",
    (ownerKind) => {
      const fixture = createImplicitMultiTableDeleteFixture();
      const ruleId = ownerKind === "conditional-format"
        ? fixture.engine.addConditionalFormatRule(fixture.sheetId, {
            ranges: [fixture.deleteInput.range],
            condition: { type: "formula", formula: "=[@Removed]>0" },
            format: { bold: true },
          })
        : fixture.engine.addCustomFormulaDataValidationRule(fixture.sheetId, {
            ranges: [fixture.deleteInput.range],
            formula: "=[@Removed]>0",
          });
      expect(ruleId).not.toBeNull();

      expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toEqual({
        ok: true,
        changed: true,
      });

      if (ownerKind === "conditional-format") {
        expect(fixture.engine.getSheet(fixture.sheetId)?.conditionalFormats?.some(
          (rule) => rule.id === ruleId,
        )).toBe(false);
      } else {
        expect(fixture.engine.getDataValidationRules(fixture.sheetId).some(
          (rule) => rule.id === ruleId,
        )).toBe(false);
      }
    },
  );

  it("still invalidates implicit rule formulas owned by one table context", () => {
    const fixture = createImplicitMultiTableDeleteFixture();
    const conditionalFormatId = fixture.engine.addConditionalFormatRule(
      fixture.sheetId,
      {
        ranges: [fixture.ownerRanges[0]!],
        condition: { type: "formula", formula: "=[@Removed]>0" },
        format: { bold: true },
      },
    );
    const validationId = fixture.engine.addCustomFormulaDataValidationRule(
      fixture.sheetId,
      {
        ranges: [fixture.ownerRanges[0]!],
        formula: "=[@Removed]>0",
      },
    );
    expect(conditionalFormatId).not.toBeNull();
    expect(validationId).not.toBeNull();

    expect(fixture.engine.deleteRangeCells(fixture.deleteInput)).toEqual({
      ok: true,
      changed: true,
    });

    expect(fixture.engine.getSheet(fixture.sheetId)?.conditionalFormats?.find(
      (rule) => rule.id === conditionalFormatId,
    )?.condition).toEqual({ type: "formula", formula: "=#REF!>0" });
    expect(fixture.engine.getDataValidationRules(fixture.sheetId).find(
      (rule) => rule.id === validationId,
    )?.condition).toMatchObject({ kind: "customFormula", formula: "=#REF!>0" });
    expect(fixture.engine.getTable(fixture.firstTable.id)?.columns.map(
      (column) => column.name,
    )).toEqual(["First", "Last"]);
    expect(fixture.engine.getTable(fixture.secondTable.id)?.columns.map(
      (column) => column.name,
    )).toEqual(["First", "Removed", "Last"]);
  });

  it("applies multiple table invalidations to every occurrence in one shared formula", () => {
    const fixture = createImplicitMultiTableDeleteFixture();
    const ruleId = fixture.engine.addConditionalFormatRule(fixture.sheetId, {
      ranges: fixture.ownerRanges,
      condition: {
        type: "formula",
        formula: "=[@Removed]+[@[Removed]]+T[Removed]+U[Removed]",
      },
      format: { bold: true },
    });
    expect(ruleId).not.toBeNull();

    expect(fixture.engine.deleteRangeCells({
      sheetId: fixture.sheetId,
      range: { start: { row: 1, col: 2 }, end: { row: 5, col: 2 } },
      shift: "left",
    })).toEqual({ ok: true, changed: true });

    expect(fixture.engine.getSheet(fixture.sheetId)?.conditionalFormats?.find(
      (rule) => rule.id === ruleId,
    )?.condition).toEqual({
      type: "formula",
      formula: "=#REF!+#REF!+#REF!+#REF!",
    });
    expect(fixture.engine.getTable(fixture.firstTable.id)?.columns.map(
      (column) => column.name,
    )).toEqual(["First", "Last"]);
    expect(fixture.engine.getTable(fixture.secondTable.id)?.columns.map(
      (column) => column.name,
    )).toEqual(["First", "Last"]);
  });

  it("applies intentional fully-contained deletion effects through every owner transformer", () => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
    const ownedRange = {
      start: { row: 1, col: 1 },
      end: { row: 2, col: 1 },
    };
    expect(engine.setCellInput(sheetId, 1, 1, "remove")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 2, 1, "survive")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 0, 3, "=B2")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 1, 3, "=SUM(B2:B3)")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 2, 3, "link")).toEqual({ ok: true });
    expect(engine.setCellHyperlink(sheetId, 2, 3, {
      kind: "range",
      sheetId,
      range: ownedRange,
    })).toBe(true);
    expect(engine.defineNamedRange("Owned", {
      sheetId,
      start: ownedRange.start,
      end: ownedRange.end,
    })).toBe(true);
    expect(engine.addConditionalFormatRule(sheetId, {
      ranges: [ownedRange],
      condition: { type: "formula", formula: "=SUM(B2:B3)>0" },
      format: { bold: true },
    })).not.toBeNull();
    expect(engine.addListDataValidationRule(sheetId, {
      ranges: [ownedRange],
      values: ["survive"],
    })).not.toBeNull();
    expect(engine.setWorksheetPrintSettings(sheetId, {
      printArea: [ownedRange],
    })).toBe(true);
    const chart = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 5, col: 5 } },
      chart: {
        source: {
          kind: "range",
          sheetId,
          range: ownedRange,
          orientation: "columns",
        },
      },
    });
    expect(chart).not.toBeNull();

    expect(engine.deleteRangeCells({ sheetId, range: deleteUp, shift: "up" }))
      .toEqual({ ok: true, changed: true });
    const projected = {
      start: { row: 1, col: 1 },
      end: { row: 1, col: 1 },
    };
    expect(engine.getCellData(sheetId, 1, 1)?.input).toBe("survive");
    expect(engine.getCellData(sheetId, 0, 3)?.input).toBe("=#REF!");
    expect(engine.getCellData(sheetId, 1, 3)?.input).toBe("=SUM(B2:B2)");
    expect(engine.getCellData(sheetId, 2, 3)?.hyperlink).toMatchObject({
      kind: "range",
      range: projected,
    });
    expect(engine.getNamedRange("Owned", sheetId)).toMatchObject(projected);
    expect(engine.getSheet(sheetId)?.conditionalFormats?.[0]?.ranges).toEqual([projected]);
    expect(engine.getDataValidationRules(sheetId)[0]?.ranges).toEqual([projected]);
    expect(engine.getWorksheetPrintSettings(sheetId)?.printArea).toEqual([projected]);
    expect(engine.getSheetObject(chart!.id)?.chart?.source).toMatchObject({
      kind: "range",
      range: projected,
    });
  });

  it.each(["up", "left"] as const)(
    "ignores partially referencing formula and hyperlink owners deleted by shift %s",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
      const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
      const survivor = shift === "up" ? { row: 2, col: 1 } : { row: 1, col: 2 };
      expect(engine.setCellInput(sheetId, 1, 1, "=SUM(A1:B3)"))
        .toEqual({ ok: true });
      expect(engine.setCellHyperlink(sheetId, 1, 1, {
        kind: "range",
        sheetId,
        range: partialRange,
      })).toBe(true);
      expect(engine.setCellInput(sheetId, survivor.row, survivor.col, "survivor"))
        .toEqual({ ok: true });

      expect(engine.deleteRangeCells({ sheetId, range: deleteUp, shift }))
        .toEqual({ ok: true, changed: true });
      expect(engine.getCellData(sheetId, 1, 1)).toMatchObject({ input: "survivor" });
      expect(engine.getCellData(sheetId, 1, 1)?.hyperlink).toBeUndefined();
    },
  );

  it.each(["up", "left"] as const)(
    "ignores partially referencing conditional-format and validation rules fully deleted by shift %s",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
      const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
      expect(engine.addConditionalFormatRule(sheetId, {
        ranges: [deleteUp],
        condition: { type: "formula", formula: "=SUM(A1:B3)>0" },
        format: { bold: true },
      })).not.toBeNull();
      expect(engine.addListDataValidationRule(sheetId, {
        ranges: [deleteUp],
        source: { kind: "range", sheetId, range: partialRange },
      })).not.toBeNull();
      expect(engine.addCustomFormulaDataValidationRule(sheetId, {
        ranges: [deleteUp],
        formula: "=SUM(A1:B3)>0",
      })).not.toBeNull();

      expect(engine.deleteRangeCells({ sheetId, range: deleteUp, shift }))
        .toEqual({ ok: true, changed: true });
      expect(engine.getSheet(sheetId)?.conditionalFormats).toEqual([]);
      expect(engine.getDataValidationRules(sheetId)).toEqual([]);
    },
  );

  it.each(["up", "left"] as const)(
    "ignores partially referencing calculated owners in a table deleted by shift %s",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
      const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
      const tableRange = {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 2, col: 2 },
      };
      expect(engine.setCellInput(sheetId, 1, 1, "First"))
        .toEqual({ ok: true });
      expect(engine.setCellInput(sheetId, 1, 2, "Second"))
        .toEqual({ ok: true });
      const table = engine.createTableFromRange(sheetId, tableRange);
      expect(table).not.toBeNull();
      const durableTable = unsafeGetMutableEngineStateForTest(engine).tables[table!.id]!;
      durableTable.columns[0]!.calculatedFormula = "=SUM(A1:B3)";
      durableTable.columns[0]!.total = {
        function: "sum",
        customFormula: "=SUM(A1:B3)",
      };

      expect(engine.deleteRangeCells({
        sheetId,
        range: { start: tableRange.topLeft, end: tableRange.bottomRight },
        shift,
      })).toEqual({ ok: true, changed: true });
      expect(engine.getTable(table!.id)).toBeUndefined();
    },
  );

  it("ignores a partial formula owned only by a deleted table column", () => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
    ["First", "Removed", "Last"].forEach((input, index) => {
      expect(engine.setCellInput(sheetId, 1, index + 1, input))
        .toEqual({ ok: true });
    });
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 2, col: 3 },
    });
    expect(table).not.toBeNull();
    const [firstId, removedId, lastId] = table!.columns.map((column) => column.id);
    const removedColumn = unsafeGetMutableEngineStateForTest(engine).tables[table!.id]!.columns[1]!;
    removedColumn.calculatedFormula = "=SUM(A1:B3)";
    removedColumn.total = { function: "sum", customFormula: "=SUM(A1:B3)" };

    expect(engine.deleteRangeCells({
      sheetId,
      range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
      shift: "left",
    })).toEqual({ ok: true, changed: true });
    expect(engine.getTable(table!.id)?.columns.map((column) => column.id))
      .toEqual([firstId, lastId]);
    expect(engine.getTable(table!.id)?.columns.some((column) => column.id === removedId))
      .toBe(false);
  });

  it.each(["up", "left"] as const)(
    "ignores partial chart references when the anchored chart is deleted by shift %s",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
      const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
      const chart = engine.createChartSheetObject(sheetId, {
        anchor: { cell: { row: 1, col: 1 } },
        chart: {
          source: {
            kind: "range",
            sheetId,
            range: partialRange,
            orientation: "columns",
          },
        },
      });
      expect(chart).not.toBeNull();

      expect(engine.deleteRangeCells({ sheetId, range: deleteUp, shift }))
        .toEqual({ ok: true, changed: true });
      expect(engine.getSheetObject(chart!.id)).toBeUndefined();
    },
  );

  it.each(["up", "left"] as const)(
    "still rejects a surviving table formula owner with a partial range on shift %s",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
      const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
      expect(engine.setCellInput(sheetId, 3, 4, "Header"))
        .toEqual({ ok: true });
      const table = engine.createTableFromRange(sheetId, {
        topLeft: { row: 3, col: 4 },
        bottomRight: { row: 4, col: 4 },
      });
      expect(table).not.toBeNull();
      unsafeGetMutableEngineStateForTest(engine).tables[table!.id]!.columns[0]!.calculatedFormula = "=SUM(A1:B3)";

      expectRejectedAtomically(engine, { sheetId, range: deleteUp, shift });
    },
  );

  it.each(["up", "left"] as const)(
    "detaches a table-backed chart when shift %s removes the whole table",
    (shift) => {
      const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
      const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
      const chartSheetId = engine.addSheet();
      [["Category", "Value"], ["A", "10"]].forEach((row, rowIndex) => {
        row.forEach((input, colIndex) => {
          expect(engine.setCellInput(sheetId, rowIndex + 1, colIndex + 1, input))
            .toEqual({ ok: true });
        });
      });
      const table = engine.createTableFromRange(sheetId, {
        topLeft: { row: 1, col: 1 },
        bottomRight: { row: 2, col: 2 },
      });
      expect(table).not.toBeNull();
      const chart = engine.createChartSheetObject(chartSheetId, {
        anchor: { cell: { row: 0, col: 0 } },
        chart: {
          source: {
            kind: "table",
            tableId: table!.id,
            columnIds: table!.columns.map((column) => column.id),
            orientation: "columns",
          },
        },
      });
      expect(engine.getResolvedChartData(chart!.id)).not.toBeNull();

      expect(engine.deleteRangeCells({
        sheetId,
        range: { start: { row: 1, col: 1 }, end: { row: 2, col: 2 } },
        shift,
      })).toEqual({ ok: true, changed: true });
      expect(engine.getTable(table!.id)).toBeUndefined();
      expect(engine.getSheetObject(chart!.id)?.chart?.source).toBeUndefined();
      expect(engine.getResolvedChartData(chart!.id)).toBeNull();
    },
  );

  it("reconciles explicit table chart columns when shift left removes a table column", () => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
    [["Category", "Region", "Value"], ["A", "North", "10"]].forEach(
      (row, rowIndex) => row.forEach((input, colIndex) => {
        expect(engine.setCellInput(sheetId, rowIndex + 1, colIndex + 1, input))
          .toEqual({ ok: true });
      }),
    );
    const table = engine.createTableFromRange(sheetId, {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 2, col: 3 },
    });
    expect(table).not.toBeNull();
    const [categoryId, removedId, valueId] = table!.columns.map((column) => column.id);
    const survivingChart = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 0, col: 5 } },
      chart: {
        source: {
          kind: "table",
          tableId: table!.id,
          columnIds: [categoryId!, removedId!, valueId!],
          orientation: "columns",
        },
      },
    });
    const detachedChart = engine.createChartSheetObject(sheetId, {
      anchor: { cell: { row: 3, col: 5 } },
      chart: {
        source: {
          kind: "table",
          tableId: table!.id,
          columnIds: [removedId!],
          orientation: "columns",
        },
      },
    });

    expect(engine.deleteRangeCells({
      sheetId,
      range: { start: { row: 1, col: 2 }, end: { row: 2, col: 2 } },
      shift: "left",
    })).toEqual({ ok: true, changed: true });
    expect(engine.getTable(table!.id)?.columns.map((column) => column.id))
      .toEqual([categoryId, valueId]);
    expect(engine.getSheetObject(survivingChart!.id)?.chart?.source).toEqual({
      kind: "table",
      tableId: table!.id,
      columnIds: [categoryId, valueId],
      orientation: "columns",
    });
    expect(engine.getResolvedChartData(survivingChart!.id)).toMatchObject({
      categories: ["A"],
      series: [{ name: "Value", values: [10] }],
    });
    expect(engine.getSheetObject(detachedChart!.id)?.chart?.source).toBeUndefined();
    expect(engine.getResolvedChartData(detachedChart!.id)).toBeNull();
  });

  it.each([
    {
      shift: "up" as const,
      merge: { topLeft: { row: 1, col: 1 }, bottomRight: { row: 2, col: 1 } },
    },
    {
      shift: "left" as const,
      merge: { topLeft: { row: 1, col: 1 }, bottomRight: { row: 1, col: 2 } },
    },
  ])("drops a merge collapsed to one cell by shift $shift", ({ shift, merge }) => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
    expect(engine.mergeRange(sheetId, merge)).toEqual({ ok: true, changed: true });

    expect(engine.deleteRangeCells({ sheetId, range: deleteUp, shift }))
      .toEqual({ ok: true, changed: true });
    expect(engine.getSheet(sheetId)?.merges).toEqual({});
  });

  it.each(([
    "up",
    "left",
  ] as const).flatMap((shift) => ([
    "cell formula",
    "conditional-format range",
    "data-validation range",
    "data-validation list source",
    "named range",
    "range hyperlink",
    "print area",
    "chart range",
  ] as const).map((owner) => ({ owner, shift }))))(
    "rejects a partially lane-crossing $owner on shift $shift",
    ({ owner, shift }) => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 1, 1, "remove")).toEqual({ ok: true });
    if (owner === "cell formula") {
      expect(engine.setCellInput(sheetId, 0, 4, "=SUM(A1:B3)"))
        .toEqual({ ok: true });
    } else if (owner === "conditional-format range") {
      expect(engine.addConditionalFormatRule(sheetId, {
        ranges: [partialRange],
        condition: { type: "text", operator: "contains", value: "x" },
        format: { bold: true },
      })).not.toBeNull();
    } else if (owner === "data-validation range") {
      expect(engine.addListDataValidationRule(sheetId, {
        ranges: [partialRange],
        values: ["x"],
      })).not.toBeNull();
    } else if (owner === "data-validation list source") {
      expect(engine.addListDataValidationRule(sheetId, {
        ranges: [{ start: { row: 0, col: 4 }, end: { row: 0, col: 4 } }],
        source: { kind: "range", sheetId, range: partialRange },
      })).not.toBeNull();
    } else if (owner === "named range") {
      expect(engine.defineNamedRange("Partial", {
        sheetId,
        start: partialRange.start,
        end: partialRange.end,
      })).toBe(true);
    } else if (owner === "range hyperlink") {
      expect(engine.setCellInput(sheetId, 0, 4, "link")).toEqual({ ok: true });
      expect(engine.setCellHyperlink(sheetId, 0, 4, {
        kind: "range",
        sheetId,
        range: partialRange,
      })).toBe(true);
    } else if (owner === "print area") {
      expect(engine.setWorksheetPrintSettings(sheetId, { printArea: [partialRange] }))
        .toBe(true);
    } else {
      expect(engine.createChartSheetObject(sheetId, {
        anchor: { cell: { row: 5, col: 5 } },
        chart: {
          source: {
            kind: "range",
            sheetId,
            range: partialRange,
            orientation: "columns",
          },
        },
      })).not.toBeNull();
    }

      expectRejectedAtomically(engine, { sheetId, range: deleteUp, shift });
    },
  );

  it.each([
    ["locked lane", null],
    ["partly editable lane", {
      start: { row: 1, col: 1 },
      end: { row: 6, col: 1 },
    }],
  ] as const)("rejects a protected %s even when row/column delete permissions exist", (
    _label,
    editableRange,
  ) => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 1, 1, "remove")).toEqual({ ok: true });
    expect(engine.setWorksheetProtection(sheetId, {
      permissions: { deleteRows: true, deleteColumns: true },
      ...(editableRange
        ? {
            editableRanges: [{
              name: "Partial lane",
              ranges: [editableRange],
              access: { kind: "open" as const },
            }],
          }
        : {}),
    })).toBe(true);
    expectRejectedAtomically(engine, { sheetId, range: deleteUp, shift: "up" });
  });

  it("allows a protected delete when the complete affected lane is openly editable", () => {
    const engine = new SpreadsheetEngine({ cols: 8, persistence: null, rows: 8 });
    const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 1, 1, "remove")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 2, 1, "survive")).toEqual({ ok: true });
    expect(engine.setWorksheetProtection(sheetId, {
      editableRanges: [{
        name: "Complete lane",
        ranges: [{ start: { row: 1, col: 1 }, end: { row: 7, col: 1 } }],
        access: { kind: "open" },
      }],
    })).toBe(true);

    expect(engine.deleteRangeCells({ sheetId, range: deleteUp, shift: "up" }))
      .toEqual({ ok: true, changed: true });
    expect(engine.getCellData(sheetId, 1, 1)?.input).toBe("survive");
  });

  it.each([
    ["null", () => null, "invalidDeleteInput"],
    ["unknown key", (base: WorkbookRangeDeleteCellsInput) => ({ ...base, extra: true }), "invalidDeleteInput"],
    ["diagonal shift", (base: WorkbookRangeDeleteCellsInput) => ({ ...base, shift: "diagonal" }), "invalidDeleteInput"],
    ["top-level keys", (base: WorkbookRangeDeleteCellsInput) => new Proxy(base, {
      ownKeys: () => { throw new Error("hostile keys"); },
    }), "invalidDeleteInput"],
    ["revoked outer proxy", (base: WorkbookRangeDeleteCellsInput) => {
      const hostile = Proxy.revocable(base, {});
      hostile.revoke();
      return hostile.proxy;
    }, "invalidDeleteInput"],
    ["sheet getter", (base: WorkbookRangeDeleteCellsInput) => Object.defineProperty(
      { ...base },
      "sheetId",
      { enumerable: true, get: () => { throw new Error("hostile sheet"); } },
    ), "invalidDeleteInput"],
    ["range getter", (base: WorkbookRangeDeleteCellsInput) => Object.defineProperty(
      { ...base },
      "range",
      { enumerable: true, get: () => { throw new Error("hostile range"); } },
    ), "invalidTargetRange"],
    ["nested range getter", (base: WorkbookRangeDeleteCellsInput) => ({
      ...base,
      range: Object.defineProperty(
        { end: base.range.end },
        "start",
        { enumerable: true, get: () => { throw new Error("hostile start"); } },
      ),
    }), "invalidTargetRange"],
    ["shift getter", (base: WorkbookRangeDeleteCellsInput) => Object.defineProperty(
      { ...base },
      "shift",
      { enumerable: true, get: () => { throw new Error("hostile shift"); } },
    ), "invalidDeleteInput"],
  ] as const)("totalizes hostile %s input without publishing", (_label, makeInput, code) => {
    const save = vi.fn();
    const engine = new SpreadsheetEngine({
      cols: 8,
      persistence: { load: () => null, save },
      rows: 8,
    });
    const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 1, 1, "remove")).toEqual({ ok: true });
    const base: WorkbookRangeDeleteCellsInput = {
      sheetId,
      range: deleteUp,
      shift: "up",
    };
    const input = makeInput(base);
    const before = engine.createDocumentSnapshot();
    const revision = engine.getRuntimeRevision();
    const saveCount = save.mock.calls.length;
    const listener = vi.fn();
    engine.subscribe(listener);

    expect(engine.deleteRangeCells(
      input as unknown as WorkbookRangeDeleteCellsInput,
    )).toMatchObject({ ok: false, error: { code } });
    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(engine.getRuntimeRevision()).toBe(revision);
    expect(listener).not.toHaveBeenCalled();
    expect(save).toHaveBeenCalledTimes(saveCount);
  });

  it.each(["__proto__", "constructor", "toString"] as const)(
    "rejects inherited worksheet id %s as missing without publishing",
    (reservedSheetId) => {
      const save = vi.fn();
      const engine = new SpreadsheetEngine({
        cols: 8,
        persistence: { load: () => null, save },
        rows: 8,
      });
      const documentBefore = engine.createDocumentSnapshot();
      const revisionBefore = engine.getRuntimeRevision();
      const saveCountBefore = save.mock.calls.length;
      const listener = vi.fn();
      const unsubscribe = engine.subscribe(listener);

      expect(engine.deleteRangeCells({
        sheetId: reservedSheetId,
        range: deleteUp,
        shift: "up",
      })).toEqual({
        ok: false,
        error: {
          code: "missingTargetSheet",
          message: "The delete-cells worksheet no longer exists.",
        },
      });

      unsubscribe();
      expect(engine.createDocumentSnapshot()).toEqual(documentBefore);
      expect(engine.getRuntimeRevision()).toBe(revisionBefore);
      expect(save).toHaveBeenCalledTimes(saveCountBefore);
      expect(listener).not.toHaveBeenCalled();
    },
  );

  it("rolls back document, volatile formulas, Pivot runtime, and publication on persistence failure", () => {
    let fail = false;
    const attemptedState: {
      current: Parameters<PersistenceAdapter["save"]>[0] | null;
    } = { current: null };
    const persistence: PersistenceAdapter = {
      load: () => null,
      save: (state) => {
        if (fail) {
          attemptedState.current = state;
          throw new Error("disk unavailable");
        }
      },
    };
    let randomCall = 0;
    const random = vi.spyOn(Math, "random").mockImplementation(() => {
      randomCall += 1;
      return randomCall / 10;
    });
    const engine = new SpreadsheetEngine({
      cols: 10,
      formulaFunctionPacks: FULL_PRESET_FORMULA_FUNCTION_PACKS,
      includeDefaultFormulaFunctionPacks: false,
      persistence,
      rows: 20,
    });
    const sheetId = unsafeGetMutableEngineStateForTest(engine).sheetOrder[0]!;
    const reportSheetId = engine.addSheet();
    expect(engine.setCellInput(sheetId, 0, 0, "remove")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 1, 0, "survive")).toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 0, 3, "=RAND()"))
      .toEqual({ ok: true });
    const values = [["Region", "Sales"], ["East", "10"], ["West", "20"]];
    values.forEach((row, rowIndex) => row.forEach((value, colIndex) => {
      expect(engine.setCellInput(sheetId, 4 + rowIndex, 4 + colIndex, value))
        .toEqual({ ok: true });
    }));
    const sourceId = "delete-cells-pivot-source";
    expect(engine.addPivotSource(createPivotRangeSource({
      id: sourceId,
      sheetId,
      range: { start: { row: 4, col: 4 }, end: { row: 6, col: 5 } },
      refreshPolicy: "onSourceChange",
    }))).not.toBeNull();
    const pivot = engine.createPivotTable({
      anchor: { row: 2, col: 0 },
      definition: {
        columnFieldIds: [],
        filters: [],
        measures: [{
          caption: "Sum of Sales",
          id: "sales-sum",
          sourceFieldId: `${sourceId}:field:2`,
          summarizeBy: "sum",
        }],
        rowFieldIds: [`${sourceId}:field:1`],
      },
      sheetId: reportSheetId,
      sourceId,
    });
    expect(pivot.ok).toBe(true);
    if (!pivot.ok) return;
    const before = engine.createDocumentSnapshot();
    const volatileBefore = unwrapCellValue(
      engine.getCellData(sheetId, 0, 3)?.value ?? null,
    );
    expect(typeof volatileBefore).toBe("number");
    const pivotBefore = engine.getPivotTableResultState(pivot.pivotTable.id);
    const revision = engine.getRuntimeRevision();
    const listener = vi.fn();
    engine.subscribe(listener);
    fail = true;

    expect(() => engine.deleteRangeCells({
      sheetId: reportSheetId,
      range: { start: { row: 0, col: 0 }, end: { row: 0, col: 9 } },
      shift: "up",
    })).toThrow("disk unavailable");
    expect(attemptedState.current?.pivotTables?.[pivot.pivotTable.id]?.anchor).toEqual({
      row: 1,
      col: 0,
    });
    expect(engine.createDocumentSnapshot()).toEqual(before);
    expect(unwrapCellValue(engine.getCellData(sheetId, 0, 3)?.value ?? null))
      .toEqual(volatileBefore);
    expect(engine.getPivotTableResultState(pivot.pivotTable.id)).toEqual(pivotBefore);
    expect(engine.getRuntimeRevision()).toBe(revision);
    expect(listener).not.toHaveBeenCalled();
    random.mockRestore();
  });
});
