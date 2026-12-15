import {expect, it, vi} from "vitest";
import {PackedGraphCodec} from "../internal/packed-graph";
import {dataHasOnlyFields, objectField, readDataField} from "../internal/cell-field";
import {ownData, type Immutable} from "../internal/owned-data";
import {CellEditor, storedCellsMatching} from "../internal/cell-store";
import {PackedCellCodec} from "../internal/packed-cell-codec";
import {createNonBlankCellFilter} from "../nonblank-cell-filter";
import {createCalculationBudget, resolveCalculationLimits, type CalculationBudget} from "../model/calculation-limits";
import type {AuthoredCell, CalculatedCell} from "../model/workbook";

it("reads packed scalar paths exactly like owned data without materializing aliased records", () => {
  const codec = new PackedGraphCodec<unknown>(), shared = {nested: {value: -0}}, holes = new Array(3); holes[1] = undefined;
  const values = [{a: shared, b: shared, items: holes, explicit: undefined, empty: {}, nil: null, no: false, zero: 0, text: ""},
    {a: {nested: {value: NaN}}, items: ["first", "second"], explicit: "new"}, 7, null].map(ownData);
  const pack = codec.pack(values), paths = [[], ["a"], ["a", "nested", "value"], ["b", "nested"], ["items", "length"],
    ["items", "length", "x"], ["items", "0"], ["items", "1"], ["explicit"], ["empty"], ["nil"], ["no"], ["zero"], ["text"], ["missing", "x"]];
  for (const [slot, value] of values.entries()) for (const path of paths) expect(codec.field(pack, slot, path)).toBe(readDataField(value, path));
  for (const [slot, value] of values.entries()) for (const path of paths) for (const allowed of [[], ["nested"], ["length"], ["1", "2"], ["value"]])
    for (const exact of [false, true]) expect(codec.hasOnlyFields(pack, slot, path, allowed, exact)).toBe(dataHasOnlyFields(value, path, allowed, exact));
  expect(codec.field(pack, 0, ["a"])).toBe(objectField);
});

it("matches generic filtering and work charges for defined formats and multiline layers", () => {
  const samples: Partial<AuthoredCell>[] = [
    {}, {format: {}}, {format: {fontSize: undefined}}, {format: {fontSize: 0}}, {format: {fontSize: 12}},
    {format: {displayFormat: "first\nsecond"}}, {content: {kind: "literal", input: "a\nb", value: "a\nb"}},
    {content: {kind: "formula", formula: "=A1"}}, {format: {fontFamily: ""}},
  ];
  const cells: AuthoredCell[] = samples.map(sample => ({content: {kind: "literal", input: "1", value: {kind: "number", value: 1}}, ...sample}));
  const build = (packed: boolean) => {
    const authored = new CellEditor<AuthoredCell>(null, packed ? new PackedCellCodec() : undefined);
    const calculated = new CellEditor<CalculatedCell>(null, packed ? new PackedCellCodec() : undefined);
    for (let row = 0; row < 64; row++) {authored.set(row, 0, cells[row % cells.length]); calculated.set(row, 1, {value: row % 11 === 0 ? "line\rbreak" : {kind: "number", value: row}});}
    return {cells: authored.finish().cells, calculated: calculated.finish().cells};
  };
  const sources = [build(false), build(true)], filter = {formatFields: ["fontSize", "fontFamily"] as const, multilineText: true, multilineDisplayFormat: true};
  const results = sources.map(source => {
    let charges = 0;
    const original = createCalculationBudget(resolveCalculationLimits());
    const budget: CalculationBudget = {...original, charge: (name, amount) => {if (name === "maxExpressionSteps") charges += amount; original.charge(name, amount);}};
    const prepared = createNonBlankCellFilter(source, filter, budget, {rows: 64, columns: 2});
    const cold = [0, 1].map(layer => [...prepared.cells(layer, 0, 0, 63, 1)]), coldCharges = charges;
    const warm = [0, 1].map(layer => [...prepared.cells(layer, 0, 0, 63, 1)]);
    return {cold, warm, coldCharges, warmCharges: charges - coldCharges};
  });
  expect(results[1]).toEqual(results[0]);
  // Independent oracle: the original logical predicate route, with the same
  // setup and format-presence charges, rather than another scalar reader.
  let charges = 2;
  const lineBreak = (value: unknown) => typeof value === "string" && /[\r\n]/.test(value);
  const logical = (value: Immutable<AuthoredCell>) => {
    if (value.format) {
      charges += 2;
      if (Object.hasOwn(value.format, "fontSize") && value.format.fontSize !== undefined
        || Object.hasOwn(value.format, "fontFamily") && value.format.fontFamily !== undefined
        || lineBreak(value.format.displayFormat)) return true;
    }
    return value.content.kind === "literal" && lineBreak(value.content.value);
  };
  const caches = [new WeakMap<object, boolean>(), new WeakMap<object, boolean>()], source = sources[0];
  const scan = () => [
    [...storedCellsMatching(source.cells, logical, caches[0], () => charges++)],
    [...storedCellsMatching(source.calculated, value => lineBreak(value.value), caches[1], () => charges++)],
  ];
  expect(scan()).toEqual(results[0].cold); expect(charges).toBe(results[0].coldCharges);
  const before = charges; expect(scan()).toEqual(results[0].warm); expect(charges - before).toBe(results[0].warmCharges);
});

it("performs zero full graph reads for a cold nonmatching packed scan", () => {
  const editor = new CellEditor<AuthoredCell>(null, new PackedCellCodec());
  for (let row = 0; row < 128; row++) editor.set(row, 0, {content: {kind: "literal", input: String(row), value: {kind: "number", value: row}}});
  const source = {cells: editor.finish().cells, calculated: null}, reads = vi.spyOn(PackedGraphCodec.prototype, "read");
  try {
    const prepared = createNonBlankCellFilter(source, {formatFields: ["fontSize"], multilineText: true}, createCalculationBudget(resolveCalculationLimits()), {rows: 128, columns: 1});
    expect([...prepared.cells(0, 0, 0, 127, 0)]).toEqual([]); expect(reads).not.toHaveBeenCalled();
  } finally {reads.mockRestore();}
});

it("treats false and object-valued formatting fields as defined", () => {
  const editor = new CellEditor<AuthoredCell>(null, new PackedCellCodec()), content = {kind: "literal" as const, input: "1", value: {kind: "number" as const, value: 1}};
  const formats = [{}, {bold: undefined}, {bold: false}, {fontSize: 0}, {fontFamily: ""}, {iconSet: {iconSet: "3Arrows" as const, iconIndex: 0 as const, showValue: false}}, {}, {}];
  formats.forEach((format, row) => editor.set(row, 0, {content, format}));
  const source = {cells: editor.finish().cells, calculated: null}, budget = createCalculationBudget(resolveCalculationLimits());
  const prepared = createNonBlankCellFilter(source, {formatFields: ["bold", "fontSize", "fontFamily", "iconSet"]}, budget, {rows: 8, columns: 1});
  expect([...prepared.cells(0, 0, 0, 7, 0)]).toEqual([[2, 0], [3, 0], [4, 0], [5, 0]]);
});

it("caches frozen descriptors across slots while mutable paths follow their current keys", () => {
  const codec = new PackedGraphCodec<unknown>(), pack = codec.pack([ownData({items: [1], number: -0, text: "first"}), ownData({items: [1, 2], number: 9, text: "second"})]);
  const number = Object.freeze(["number"]), text = Object.freeze(["text"]), length = Object.freeze(["items", "length"]), missing = Object.freeze(["absent"]);
  expect(codec.field(pack, 0, number)).toBe(-0); expect(codec.field(pack, 1, number)).toBe(9);
  expect(codec.field(pack, 0, text)).toBe("first"); expect(codec.field(pack, 1, text)).toBe("second");
  expect(codec.field(pack, 0, length)).toBe(1); expect(codec.field(pack, 1, length)).toBe(2);
  expect(codec.field(pack, 0, missing)).toBeUndefined(); expect(codec.field(pack, 1, missing)).toBeUndefined();
  const mutable = ["number"]; expect(codec.field(pack, 0, mutable)).toBe(-0); mutable[0] = "text"; expect(codec.field(pack, 0, mutable)).toBe("first");
  const projected = codec.packCaptured([codec.project(pack, 0, [{key: "size", path: length}]), codec.project(pack, 1, [{key: "size", path: length}])]);
  expect(codec.read(projected, 0)).toEqual({size: 1}); expect(codec.read(projected, 1)).toEqual({size: 2});
});

it("checks dense merge availability and covered coordinates without expanding graph records", async () => {
  const {inspectCellMerge, planCellMerge} = await import("../features/cell-merge-plan");
  const authored = new CellEditor<AuthoredCell>(null, new PackedCellCodec()), calculated = new CellEditor<CalculatedCell>(null, new PackedCellCodec());
  for (let row = 0; row < 128; row++) for (let col = 0; col < 2; col++) {
    authored.set(row, col, {content: {kind: "literal", input: "1", value: {kind: "number", value: 1}}}); calculated.set(row, col, {value: {kind: "number", value: 1}});
  }
  const cells = authored.finish().cells, results = calculated.finish().cells, input = {cells, calculated: results, grid: {rows: 128, cols: 2}, merges: {}, blocked: []};
  const range = {start: {row: 0, col: 0}, end: {row: 127, col: 1}}, reads = vi.spyOn(PackedGraphCodec.prototype, "read");
  try {
    for (const mode of ["all", "horizontal", "vertical"] as const) expect(inspectCellMerge(input, range, mode, createCalculationBudget(resolveCalculationLimits()))).toEqual({changed: true, requiresDiscard: true});
    expect(planCellMerge(input, range, "all", createCalculationBudget(resolveCalculationLimits())).covered).toHaveLength(255);
    expect(reads).not.toHaveBeenCalled();
  } finally {reads.mockRestore();}
  const spill = new CellEditor(results); spill.set(63, 1, {value: {kind: "number", value: 1}, spill: {kind: "child", anchor: {row: 62, col: 1}}});
  expect(() => inspectCellMerge({...input, calculated: spill.finish().cells}, range, "all", createCalculationBudget(resolveCalculationLimits()))).toThrow("spilled");
  expect(() => inspectCellMerge({...input, blocked: [range]}, range, "all", createCalculationBudget(resolveCalculationLimits()))).toThrow("table or generated");
  expect(() => inspectCellMerge(input, range, "all", createCalculationBudget(resolveCalculationLimits({maxCellReads: 255})))).toThrow("maxCellReads");
});
