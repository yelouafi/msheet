import { describe, expect, expectTypeOf, it } from "vitest";
import {
  SpreadsheetEngine,
  type FormulaFunctionPack,
} from "../SpreadsheetEngine";
import type { FormulaFunctionDefinition } from "@msheet/formula/function-definition";
import { createArrayValue } from "@msheet/formula/reference-value";
import { numberBackend, type NumericBackend } from "@msheet/core/numeric";
import { createPivotRangeSource } from "../pivot/source";
import { getReadonlyRuntimeView } from "../readonly-runtime-view";
import {
  SPREADSHEET_ENGINE_METHOD_NAMES,
  SPREADSHEET_ENGINE_OBJECT_READ_OWNERSHIP,
} from "../spreadsheet-engine-api";

describe("Workbook public read-only runtime views", () => {
  it("keeps its kernel in an ECMAScript-private slot", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    expect(Reflect.ownKeys(engine)).not.toContain("kernel");
    expect((engine as unknown as { kernel?: unknown }).kernel).toBeUndefined();
    (engine as unknown as { kernel?: unknown }).kernel = { state: { hostile: true } };
    expect(engine.getState().sheetOrder).toHaveLength(1);
    expect((engine as unknown as { kernel?: unknown }).kernel).toEqual({
      state: { hostile: true },
    });
  });

  it("enforces the deep read contract and directs clone users to snapshots", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const state = engine.getState();
    const sheetId = state.sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "source")).toEqual({ ok: true });

    const published = engine.getState();
    const sheet = engine.getSheet(sheetId)!;
    const cell = engine.getCellData(sheetId, 0, 0)!;
    expectTypeOf(published.sheetOrder).toEqualTypeOf<readonly string[]>();
    expectTypeOf(cell.input).toEqualTypeOf<string>();
    expect(engine.getState()).toBe(published);
    expect(engine.getSheet(sheetId)).toBe(sheet);
    expect(engine.getCellData(sheetId, 0, 0)).toBe(cell);
    expect(published.sheets[sheetId]).toBe(sheet);

    expect(() => {
      (cell as unknown as { input: string }).input = "mutated";
    }).toThrow(/read-only/);
    expect(() => {
      (sheet.cells as unknown as Record<string, unknown>)["1,1"] = {};
    }).toThrow(/read-only/);
    expect(() => delete (sheet.cells as unknown as Record<string, unknown>)["0,0"])
      .toThrow(/read-only/);
    expect(() => Object.defineProperty(cell, "input", { value: "mutated" }))
      .toThrow(/read-only/);
    expect(() => Object.setPrototypeOf(cell, null)).toThrow(/read-only/);
    expect(() => Object.preventExtensions(cell)).toThrow(/read-only/);
    expect(() => (published.sheetOrder as unknown as string[]).push("hostile"))
      .toThrow(/read-only/);

    expect(() => structuredClone(published)).toThrow();
    expect(structuredClone(engine.createDocumentSnapshot())).toEqual(
      engine.createDocumentSnapshot(),
    );
    expect(engine.getCellData(sheetId, 0, 0)?.input).toBe("source");
  });

  it("does not leak raw objects through property descriptors", () => {
    const engine = new SpreadsheetEngine({ persistence: null });
    const state = engine.getState();
    const sheetsDescriptor = Object.getOwnPropertyDescriptor(state, "sheets")!;
    const descriptors = Object.getOwnPropertyDescriptors(state);
    expect(sheetsDescriptor.value).toBe(state.sheets);
    expect(descriptors.sheets!.value).toBe(state.sheets);
    expect(() => {
      (sheetsDescriptor.value as Record<string, unknown>).hostile = {};
    }).toThrow(/read-only/);
    expect(() => {
      (descriptors.sheets!.value as Record<string, unknown>).hostile = {};
    }).toThrow(/read-only/);
  });

  it("reuses the same lazy wrappers across repeated cell and nested-field reads", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "1234")).toEqual({ ok: true });
    expect(engine.formatCells(sheetId, [{ row: 0, col: 0 }], { bold: true }))
      .toEqual({ ok: true });

    const cell = engine.getCellData(sheetId, 0, 0)!;
    const format = cell.format!;
    const source = cell.source!;
    for (let index = 0; index < 1_000; index += 1) {
      expect(engine.getCellData(sheetId, 0, 0)).toBe(cell);
      expect(engine.getCellData(sheetId, 0, 0)?.format).toBe(format);
      expect(engine.getCellData(sheetId, 0, 0)?.source).toBe(source);
    }
  });

  it("protects the shared Pivot source cache without cloning it per read", () => {
    const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    engine.setCellInput(sheetId, 0, 0, "Region");
    engine.setCellInput(sheetId, 1, 0, "North");
    const sourceId = "readonly-cache-source";
    expect(engine.addPivotSource(createPivotRangeSource({
      id: sourceId,
      sheetId,
      range: { start: { row: 0, col: 0 }, end: { row: 1, col: 0 } },
    }))).not.toBeNull();

    const cached = engine.getCachedResolvedPivotSource(sourceId)!;
    expect(engine.getCachedResolvedPivotSource(sourceId)).toBe(cached);
    if (false) {
      // @ts-expect-error Public Pivot cache fields are deeply read-only.
      cached.fields[0]!.name = "hostile";
    }
    expect(() => {
      (cached.fields[0] as { name: string }).name = "hostile";
    }).toThrow(/read-only/);
    expect(() => {
      (cached.records[0] as Record<string, unknown>).hostile = "value";
    }).toThrow(/read-only/);
    expect(engine.getCachedResolvedPivotSource(sourceId)?.fields[0]?.name)
      .toBe("Region");
  });

  it("audits every shared public getter under an explicit ownership policy", () => {
    expect(Object.entries(SPREADSHEET_ENGINE_OBJECT_READ_OWNERSHIP)
      .filter(([, ownership]) => ownership === "runtime-membrane")
      .map(([methodName]) => methodName)
      .sort()).toEqual([
        "evaluateDefinedNameValue",
        "getCachedResolvedPivotSource",
        "getCellData",
        "getMergeInfo",
        "getSheet",
        "getState",
      ]);
    expect(SPREADSHEET_ENGINE_OBJECT_READ_OWNERSHIP.getFormulaFunctionRegistry)
      .toBe("intrinsic-readonly");
    expect(SPREADSHEET_ENGINE_OBJECT_READ_OWNERSHIP.getRuntimeIdentity)
      .toBe("frozen-token");
    expect(SPREADSHEET_ENGINE_OBJECT_READ_OWNERSHIP.getNumericBackend)
      .toBe("intrinsic-readonly");
    expect(new Set(SPREADSHEET_ENGINE_METHOD_NAMES).size)
      .toBe(SPREADSHEET_ENGINE_METHOD_NAMES.length);
    expect(Object.keys(SPREADSHEET_ENGINE_OBJECT_READ_OWNERSHIP).every(
      (methodName) => SPREADSHEET_ENGINE_METHOD_NAMES.includes(
        methodName as typeof SPREADSHEET_ENGINE_METHOD_NAMES[number],
      ),
    )).toBe(true);

    const engine = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 2, 0, "42")).toEqual({ ok: true });
    expect(engine.defineNamedRange("OwnedValue", {
      sheetId,
      start: { row: 2, col: 0 },
      end: { row: 2, col: 0 },
    })).toBe(true);
    expect(engine.mergeRange(sheetId, {
      topLeft: { row: 0, col: 0 },
      bottomRight: { row: 0, col: 1 },
    })).toEqual({ ok: true, changed: true });

    const merge = engine.getMergeInfo(sheetId, { row: 0, col: 0 })!;
    const namedValue = engine.evaluateDefinedNameValue("OWNEDVALUE")!;
    expectTypeOf(merge.region).toMatchTypeOf<{
      readonly start: { readonly row: number; readonly col: number };
      readonly end: { readonly row: number; readonly col: number };
    }>();
    if (false) {
      // @ts-expect-error Merge read models are deeply read-only.
      merge.region.end.col = 7;
      if (typeof namedValue === "object" && namedValue) {
        // @ts-expect-error Object-valued defined names are deeply read-only.
        namedValue.kind = "number";
      }
    }
    expect(() => {
      (merge.region.end as { col: number }).col = 7;
    }).toThrow(/read-only/);
    expect(() => {
      (namedValue as { value: number }).value = 99;
    }).toThrow(/read-only/);
    expect(engine.getMergeInfo(sheetId, { row: 0, col: 0 })?.region.end.col).toBe(1);
    expect(engine.evaluateDefinedNameValue("OWNEDVALUE")).toEqual({
      kind: "number",
      value: 42,
    });
    expect(Object.isFrozen(engine.getFormulaFunctionRegistry())).toBe(true);
    if (false) {
      const registry = engine.getFormulaFunctionRegistry();
      // @ts-expect-error Public registry methods are statically read-only.
      registry.resolveFunctionId = () => "hostile";
    }
    expect(Object.isFrozen(engine.getRuntimeIdentity())).toBe(true);
  });

  it("owns persistence-loaded graphs before warming delete-planning caches", () => {
    const source = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const sheetId = source.getState().sheetOrder[0]!;
    ["First", "Removed", "Last"].forEach((input, index) => {
      expect(source.setCellInput(sheetId, 1, index + 1, input)).toEqual({ ok: true });
    });
    expect(source.createTableFromRange(sheetId, {
      topLeft: { row: 1, col: 1 },
      bottomRight: { row: 2, col: 3 },
    }, { name: "T" })).not.toBeNull();
    const ownerSheetId = source.addSheet();
    expect(source.setCellInput(ownerSheetId, 0, 0, "=T[Removed]"))
      .toEqual({ ok: true });

    const retainedDocument = source.createPersistedState();
    const engine = new SpreadsheetEngine({
      persistence: {
        load: () => retainedDocument,
        save: () => {},
      },
      rows: 8,
      cols: 8,
    });
    const deleteRange = {
      start: { row: 1, col: 2 },
      end: { row: 2, col: 2 },
    };
    expect(engine.canDeleteCells(sheetId, deleteRange, "left")).toBe(true);
    const revision = engine.getRuntimeRevision();

    retainedDocument.sheets[ownerSheetId]!.cells["0,0"]!.input = "=1";
    retainedDocument.sheets[ownerSheetId]!.cells["0,0"]!.value = {
      kind: "number",
      value: 1,
    };
    retainedDocument.tables![Object.keys(retainedDocument.tables!)[0]!]!
      .columns[1]!.name = "Hostile";
    retainedDocument.sheetOrder.reverse();
    retainedDocument.customColors = ["#badbad"];

    expect(engine.getRuntimeRevision()).toBe(revision);
    expect(engine.getState().sheetOrder).toEqual([sheetId, ownerSheetId]);
    expect(engine.getCellData(ownerSheetId, 0, 0)?.input).toBe("=T[Removed]");
    expect(engine.getTable("T")?.columns[1]?.name).toBe("Removed");
    expect(engine.getCustomColors()).toEqual([]);
    expect(engine.deleteCells(sheetId, deleteRange, "left")).toBe(true);
    expect(engine.getCellData(ownerSheetId, 0, 0)?.input).toBe("=#REF!");
  });

  it("exposes an intrinsically immutable registry that owns caller definitions", () => {
    const definition: FormulaFunctionDefinition = {
      id: "owned_public",
      canonicalName: "OWNED_PUBLIC",
      category: "test",
      impl: () => "stable",
    };
    const pack: FormulaFunctionPack = { functions: [definition] };
    const engine = new SpreadsheetEngine({
      formulaFunctionPacks: [pack],
      includeDefaultFormulaFunctionPacks: false,
      persistence: null,
    });
    const sheetId = engine.getState().sheetOrder[0]!;
    const registry = engine.getFormulaFunctionRegistry();
    const registered = registry.getFunctionDefinition("owned_public")!;
    const revision = engine.getRuntimeRevision();

    expect(registered).not.toBe(definition);
    expect(Object.isFrozen(registry)).toBe(true);
    expect(Object.isFrozen(registered)).toBe(true);
    if (false) {
      // @ts-expect-error Public formula definitions are statically immutable.
      registered.impl = () => "hostile";
    }
    expect(() => {
      (registered as unknown as { impl: FormulaFunctionDefinition["impl"] }).impl = () => "hostile";
    }).toThrow();
    (definition as unknown as { impl: FormulaFunctionDefinition["impl"] }).impl = () => "hostile";
    expect(engine.getRuntimeRevision()).toBe(revision);
    expect(engine.setCellInput(sheetId, 0, 0, "=OWNED_PUBLIC()"))
      .toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 0, 0)?.value).toBe("stable");
  });

  it("owns formula-pack metadata and detects reused-input semantic changes", () => {
    const firstImpl: FormulaFunctionDefinition["impl"] = () => "first";
    const secondImpl: FormulaFunctionDefinition["impl"] = () => "second";
    const definition: FormulaFunctionDefinition = {
      id: "versioned_host",
      canonicalName: "VERSIONED_HOST",
      category: "test",
      impl: firstImpl,
    };
    const pack: FormulaFunctionPack = {
      name: "version-one",
      functions: [definition],
      localeBundles: [{
        locale: "en",
        functions: { versioned_host: { parseNames: ["VersionOne"] } },
      }],
    };
    const packs = [pack];
    const engine = new SpreadsheetEngine({
      formulaFunctionPacks: packs,
      includeDefaultFormulaFunctionPacks: false,
      persistence: null,
    });
    const sheetId = engine.getState().sheetOrder[0]!;
    const initialRevision = engine.getRuntimeRevision();

    (pack as { name?: string }).name = "version-two";
    (definition as unknown as { canonicalName: string }).canonicalName = "VERSIONED_HOST_TWO";
    (definition as unknown as { impl: FormulaFunctionDefinition["impl"] }).impl = secondImpl;
    (pack.localeBundles![0]!.functions.versioned_host!.parseNames as string[])[0] = "VersionTwo";

    expect(engine.getFormulaFunctionRegistry().resolveFunctionId("VersionOne"))
      .toBe("versioned_host");
    expect(engine.getFormulaFunctionRegistry().resolveFunctionId("VersionTwo")).toBeNull();
    expect(engine.getRuntimeRevision()).toBe(initialRevision);

    engine.setFormulaFunctionPacks(packs);
    expect(engine.getRuntimeRevision()).toBe(initialRevision + 1);
    expect(engine.getFormulaFunctionRegistry().resolveFunctionId("VersionTwo"))
      .toBe("versioned_host");
    expect(engine.setCellInput(sheetId, 0, 0, "=VERSIONED_HOST_TWO()"))
      .toEqual({ ok: true });
    expect(engine.getCellData(sheetId, 0, 0)?.value).toBe("second");

    const revision = engine.getRuntimeRevision();
    engine.setFormulaFunctionPacks([{
      name: "version-two",
      functions: [{
        id: "versioned_host",
        canonicalName: "VERSIONED_HOST_TWO",
        category: "test",
        impl: secondImpl,
      }],
      localeBundles: [{
        locale: "en",
        functions: { versioned_host: { parseNames: ["VersionTwo"] } },
      }],
    }]);
    expect(engine.getRuntimeRevision()).toBe(revision);

    const registry = engine.getFormulaFunctionRegistry();
    const snapshot = engine.createDocumentSnapshot();
    expect(() => engine.setFormulaFunctionPacks([{
      functions: [
        {
          id: "duplicate",
          canonicalName: "DUPLICATE_ONE",
          category: "test",
          impl: firstImpl,
        },
        {
          id: "duplicate",
          canonicalName: "DUPLICATE_TWO",
          category: "test",
          impl: secondImpl,
        },
      ],
    }])).toThrow(/Duplicate formula function id/);
    expect(engine.getFormulaFunctionRegistry()).toBe(registry);
    expect(engine.createDocumentSnapshot()).toEqual(snapshot);
    expect(engine.getRuntimeRevision()).toBe(revision);
  });

  it("stores owned validated scalar and spill results from trusted functions", () => {
    const retainedScalar = { kind: "number" as const, value: 7 };
    const retainedSpill = { kind: "number" as const, value: 11 };
    const pack: FormulaFunctionPack = { functions: [
      {
        id: "retained_scalar",
        canonicalName: "RETAINED_SCALAR",
        category: "test",
        impl: () => retainedScalar,
      },
      {
        id: "retained_spill",
        canonicalName: "RETAINED_SPILL",
        category: "test",
        impl: () => createArrayValue({
          height: 1,
          width: 2,
          values: [[retainedSpill, "tail"]],
        }),
      },
      {
        id: "invalid_result",
        canonicalName: "INVALID_RESULT",
        category: "test",
        impl: () => ({ hostile: true }) as never,
      },
    ] };
    const engine = new SpreadsheetEngine({
      formulaFunctionPacks: [pack],
      includeDefaultFormulaFunctionPacks: false,
      persistence: null,
      rows: 4,
      cols: 4,
    });
    const sheetId = engine.getState().sheetOrder[0]!;
    expect(engine.setCellInput(sheetId, 0, 0, "=RETAINED_SCALAR()"))
      .toEqual({ ok: true });
    expect(engine.setCellInput(sheetId, 1, 0, "=RETAINED_SPILL()"))
      .toEqual({ ok: true });
    const revision = engine.getRuntimeRevision();

    retainedScalar.value = 70;
    retainedSpill.value = 110;
    expect(engine.getCellData(sheetId, 0, 0)?.value).toEqual({ kind: "number", value: 7 });
    expect(engine.getCellData(sheetId, 1, 0)?.value).toEqual({ kind: "number", value: 11 });
    expect(engine.getCellData(sheetId, 1, 1)?.value).toBe("tail");
    expect(engine.getRuntimeRevision()).toBe(revision);

    expect(engine.setCellInput(sheetId, 2, 0, "=INVALID_RESULT()"))
      .toEqual({ ok: true });
    expect(String(engine.getCellData(sheetId, 2, 0)?.value)).toBe("#VALUE!");
  });

  it("captures and freezes a distinct numeric adapter for every engine", () => {
    const supplied: NumericBackend = { ...numberBackend };
    const first = new SpreadsheetEngine({ numericBackend: supplied, persistence: null });
    const firstBackend = first.getNumericBackend();
    expect(firstBackend).not.toBe(supplied);
    expect(Object.getPrototypeOf(firstBackend)).toBeNull();
    expect(Object.isFrozen(firstBackend)).toBe(true);
    expect(firstBackend.fromNumber(2)).toEqual({ kind: "number", value: 2 });

    (supplied as unknown as { fromNumber: NumericBackend["fromNumber"] }).fromNumber = (
      value,
    ) => ({ kind: "number", value: value + 100 });
    expect(firstBackend.fromNumber(2)).toEqual({ kind: "number", value: 2 });
    const second = new SpreadsheetEngine({ numericBackend: supplied, persistence: null });
    expect(second.getNumericBackend().fromNumber(2)).toEqual({ kind: "number", value: 102 });
    expect(second.getNumericBackend()).not.toBe(firstBackend);

    const defaultOne = new SpreadsheetEngine({ persistence: null }).getNumericBackend();
    const defaultTwo = new SpreadsheetEngine({ persistence: null }).getNumericBackend();
    expect(Object.isFrozen(numberBackend)).toBe(true);
    expect(defaultOne).not.toBe(numberBackend);
    expect(defaultTwo).not.toBe(numberBackend);
    expect(defaultOne).not.toBe(defaultTwo);
    expect(() => {
      (defaultOne as unknown as { id: string }).id = "hostile";
    }).toThrow();

    const retainedParsed = { kind: "number" as const, value: 9 };
    const resultOwner = new SpreadsheetEngine({
      numericBackend: {
        ...numberBackend,
        parseInput: () => retainedParsed,
      },
      persistence: null,
    });
    const sheetId = resultOwner.getState().sheetOrder[0]!;
    expect(resultOwner.setCellInput(sheetId, 0, 0, "9")).toEqual({ ok: true });
    const revision = resultOwner.getRuntimeRevision();
    retainedParsed.value = 99;
    expect(resultOwner.getCellData(sheetId, 0, 0)?.value)
      .toEqual({ kind: "number", value: 9 });
    expect(resultOwner.getRuntimeRevision()).toBe(revision);
  });

  it("hides mutable data prototypes and ignores inherited phantom cells", () => {
    const source = new SpreadsheetEngine({ persistence: null, rows: 8, cols: 8 });
    const document = source.createWorkbookDocument();
    const sheetId = document.sheetOrder[0]!;
    Object.setPrototypeOf(document.sheets[sheetId]!.cells, {
      "0,0": { input: "phantom", value: "phantom" },
    });
    const engine = new SpreadsheetEngine({
      persistence: { load: () => document, save: () => {} },
      rows: 8,
      cols: 8,
    });
    const revision = engine.getRuntimeRevision();

    expect(Object.getPrototypeOf(engine.getSheet(sheetId)!.cells)).toBeNull();
    expect(engine.getSheet(sheetId)!.cells["0,0"]).toBeUndefined();
    expect(engine.getCellData(sheetId, 0, 0)).toBeUndefined();
    expect(engine.createDocumentSnapshot().sheets[sheetId]!.cells["0,0"])
      .toBeUndefined();
    expect(engine.getRuntimeRevision()).toBe(revision);
  });

  it("preserves symbols, accessors, callable own methods, and identity", () => {
    const symbol = Symbol("nested");
    const nested = { value: 1 };
    const source = {
      nested,
      [symbol]: nested,
      read(this: { nested: { value: number } }) {
        return this.nested.value;
      },
    } as {
      nested: typeof nested;
      readonly accessor: typeof nested;
      [symbol]: typeof nested;
      read(): number;
    };
    Object.defineProperty(source, "accessor", {
      configurable: true,
      enumerable: true,
      get: () => nested,
      set: () => {
        throw new Error("raw setter called");
      },
    });

    const view = getReadonlyRuntimeView(source);
    expect(Object.getPrototypeOf(view)).toBeNull();
    expect(view.read()).toBe(1);
    expect(view.nested).toBe(view[symbol]);
    expect(view.accessor).toBe(view.nested);
    expect(Object.getOwnPropertyDescriptor(view, "accessor")?.get?.()).toBe(view.nested);
    expect(Object.getOwnPropertyDescriptor(view, "accessor")?.set).toBeUndefined();
    expect(getReadonlyRuntimeView(source)).toBe(view);
    expect(() => {
      (view[symbol] as { value: number }).value = 2;
    }).toThrow(/read-only/);
  });
});
