import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
async function fixture(writes: {row: number; col: number; input: string}[]) {
  const runtime = createWorkbookRuntime(options, () => {});
  const commit = async (command: WorkbookCommand) => {const result = await runtime.execute(command); expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});};
  await commit({kind: "sheet.create", name: "Data S"});
  await commit({kind: "cells.write", sheetId: "sheet-1", writes});
  const input = (row: number, col: number, sheetId = "sheet-1") => runtime.snapshot().cell(sheetId, {row, col})?.input;
  const value = (row: number, col: number, sheetId = "sheet-1") => runtime.snapshot().cell(sheetId, {row, col})?.value;
  return {runtime, commit, input, value};
}

it("keeps whole-column geometry and selects one cell by implicit intersection", async () => {
  const f = await fixture([{row: 4, col: 0, input: "7"}, {row: 4, col: 3, input: "=@A:A"}, {row: 0, col: 3, input: "=ROWS(A:A)"},
    {row: 1, col: 3, input: "=COLUMNS('Data S'!A:C)"}]);
  try {
    expect([f.value(0, 3), f.value(1, 3), f.value(4, 3)]).toEqual([1048576, 3, 7].map(value => ({kind: "number", value})));
  } finally {f.runtime.dispose();}
});

it("follows Excel through structural edits: rows never touch A:A, columns shift or break it", async () => {
  const f = await fixture([{row: 0, col: 5, input: "=ROWS(B:B)+ROWS('Data S'!B:C)+ROWS($B:$C)"}]);
  try {
    for (const command of [
      {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 2},
      {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "delete", index: 0, count: 1},
      {kind: "range.shiftCells", sheetId: "sheet-1", range: {start: {row: 0, col: 1}, end: {row: 0, col: 1}}, axis: "row", operation: "insert"},
      {kind: "range.shiftCells", sheetId: "sheet-1", range: {start: {row: 3, col: 1}, end: {row: 3, col: 1}}, axis: "column", operation: "insert"},
      {kind: "range.shiftCells", sheetId: "sheet-1", range: {start: {row: 3, col: 1}, end: {row: 3, col: 1}}, axis: "row", operation: "delete"},
    ] as const) {
      await f.commit(command);
      expect(f.runtime.snapshot().document().sheets["sheet-1"].cells.find(cell => cell.data.content.kind === "formula")?.data.content)
        .toEqual({kind: "formula", formula: "=ROWS(B:B)+ROWS('Data S'!B:C)+ROWS($B:$C)"});
    }
    const [row, col] = [1, 5];
    expect(f.input(row, col)).toBe("=ROWS(B:B)+ROWS('Data S'!B:C)+ROWS($B:$C)");
    await f.commit({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "column", operation: "insert", index: 0, count: 1});
    expect(f.input(row, col + 1)).toBe("=ROWS(C:C)+ROWS('Data S'!B:C)+ROWS($C:$D)");
    await f.commit({kind: "sheet.spliceAxis", sheetId: "sheet-2", axis: "column", operation: "delete", index: 2, count: 1});
    expect(f.input(row, col + 1)).toBe("=ROWS(C:C)+ROWS('Data S'!B:B)+ROWS($C:$D)");
    await f.commit({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "column", operation: "delete", index: 2, count: 2});
    expect(f.input(row, col - 1)).toBe("=ROWS(#REF!)+ROWS('Data S'!B:B)+ROWS(#REF!)");
  } finally {f.runtime.dispose();}
});

it("copies, fills, moves, renames and deletes sheets like Excel", async () => {
  const f = await fixture([{row: 0, col: 1, input: "=ROWS(A:A)+ROWS($A:$A)+ROWS('Data S'!A:B)"}, {row: 2, col: 0, input: "1"}]);
  try {
    await f.commit({kind: "range.fill", sheetId: "sheet-1", range: {start: {row: 0, col: 1}, end: {row: 0, col: 2}}, options: {direction: "right", kind: "copy"}});
    expect(f.input(0, 2)).toBe("=ROWS(B:B)+ROWS($A:$A)+ROWS('Data S'!B:C)");
    await f.commit({kind: "range.fill", sheetId: "sheet-1", range: {start: {row: 0, col: 1}, end: {row: 5, col: 1}}, options: {direction: "down", kind: "copy"}});
    expect(f.input(5, 1)).toBe("=ROWS(A:A)+ROWS($A:$A)+ROWS('Data S'!A:B)");
    await f.commit({kind: "range.copy", sourceSheetId: "sheet-1", sourceRange: {start: {row: 0, col: 2}, end: {row: 0, col: 2}}, targetSheetId: "sheet-1", targetStart: {row: 6, col: 0}});
    expect(f.input(6, 0)).toBe("=ROWS(#REF!)+ROWS($A:$A)+ROWS(#REF!)");
    await f.commit({kind: "range.move", sourceSheetId: "sheet-1", sourceRange: {start: {row: 2, col: 0}, end: {row: 2, col: 0}}, targetSheetId: "sheet-1", targetStart: {row: 9, col: 3}});
    expect(f.input(0, 1)).toBe("=ROWS(A:A)+ROWS($A:$A)+ROWS('Data S'!A:B)");
    await f.commit({kind: "sheet.rename", sheetId: "sheet-2", name: "D2"});
    expect(f.input(0, 1)).toBe("=ROWS(A:A)+ROWS($A:$A)+ROWS(D2!A:B)");
    await f.commit({kind: "sheet.delete", sheetId: "sheet-2"});
    expect(f.input(0, 1)).toBe("=ROWS(A:A)+ROWS($A:$A)+ROWS(#REF!)");
  } finally {f.runtime.dispose();}
});

it("keeps a relative whole-column name bound per caller through a structural edit and reload", async () => {
  const f = await fixture([{row: 0, col: 2, input: "=COLUMN(Left)"}, {row: 0, col: 5, input: "=COLUMN(Left)"}]);
  try {
    await f.commit({kind: "name.setFormula", name: "Left", sheetId: "sheet-1", baseCell: {row: 0, col: 1}, refersTo: "=Sheet1!A:A"});
    expect([f.value(0, 2), f.value(0, 5)]).toEqual([{kind: "number", value: 2}, {kind: "number", value: 5}]);
    await f.commit({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 1});
    await f.commit({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "column", operation: "insert", index: 3, count: 1});
    expect([f.value(1, 2), f.value(1, 6)]).toEqual([{kind: "number", value: 2}, {kind: "number", value: 6}]);
    const document = f.runtime.snapshot().document();
    const loaded = loadWorkbookRuntime(document, options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(document);
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 6})?.value).toEqual({kind: "number", value: 6});
    } finally {loaded.runtime.dispose();}
  } finally {f.runtime.dispose();}
});

const number = (value: number) => ({kind: "number", value});
it("reads the blank tail like Excel and keeps dense limits for computed arrays", async () => {
  const formulas = ["=SUM(A:A)", "=SUM((A:A,C:C))", "=COUNTA(A:A)", "=COUNTBLANK(A:A)", '=COUNTIF(A:A,"")', '=COUNTIF(A:A,"=")',
    '=COUNTIF(A:A,"<>")', '=COUNTIF(A:A,"<>x")', "=COUNTIF(A:A,0)", '=COUNTIF(A:A,"<5")', '=SUMIF(A:A,"",B:B)', '=SUMIF(A:A,"x",B:B)',
    '=SUMIFS(B:B,A:A,"",C:C,"")', '=COUNTIFS(A:A,"",C:C,"")', '=AVERAGEIF(A:A,"x",B:B)', '=MATCH("x",A:A,0)', "=SUMPRODUCT(B:B,C:C)",
    "=A:A*B:B", "=SUM(A:XFD)", "=SUM('Missing'!A:A)", "=SUMIF('Missing'!A:A,1)"];
  const f = await fixture([{row: 0, col: 0, input: "1"}, {row: 1, col: 0, input: "x"}, {row: 2, col: 0, input: "3"},
    {row: 1, col: 1, input: "10"}, {row: 9, col: 1, input: "100"}, {row: 1, col: 2, input: "2"},
    ...formulas.map((input, row) => ({row, col: 5, input}))]);
  try {
    // Excel 16.114.1, probed 2026-11-02: blanks match "", "=" and "<>x", never 0 or "<5".
    const blanks = 1048576 - 3;
    expect(formulas.map((_, row) => f.value(row, 5))).toEqual([
      number(4), number(6), number(3), number(blanks), number(blanks), number(blanks), number(3), number(blanks + 2), number(0), number(2),
      number(100), number(10), number(100), number(blanks), number(10), number(2), number(20),
      // A:A*B:B is a dense computed array; SUM(A:XFD) reads only used rows, and contains itself.
      expect.objectContaining({type: "#CALC!"}), expect.objectContaining({type: "#CYCLE!"}),
      expect.objectContaining({type: "#REF!"}), number(0)]);
    // A missing worksheet reads as #REF! cells, never as blanks: same as a short range.
    await f.commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 6, input: "=SUMIF('Missing'!A1:A3,1)"}, {row: 1, col: 6, input: "=COUNTIF('Missing'!A:A,\"\")"}]});
    expect([f.value(0, 6), f.value(1, 6)]).toEqual([number(0), number(0)]);
  } finally {f.runtime.dispose();}
});

it("recalculates when the used extent grows, shrinks or a spill lands past it, and a load agrees", async () => {
  const f = await fixture([{row: 0, col: 1, input: "=SUM(A:A)"}, {row: 4, col: 0, input: "=SEQUENCE(3000)"},
    {row: 1, col: 3, input: "=SEQUENCE(2000,2)"}, {row: 0, col: 2, input: "=SUM(E:E)"}, {row: 0, col: 6, input: "=SUM(B:B,C:C)"},
    {row: 100, col: 7, input: "=SEQUENCE(G1/1000000)"}, {row: 0, col: 8, input: "=COUNT(H:H)"}]);
  try {
    const sum = (n: number) => n * (n + 1) / 2;
    const check = (values: unknown[]) => expect([f.value(0, 1), f.value(0, 2), f.value(0, 6), f.value(0, 8)]).toEqual(values);
    // SEQUENCE(2000,2) is row-major: column E holds the even numbers 2..4000.
    check([number(sum(3000)), number(2 * sum(2000)), number(sum(3000) + 2 * sum(2000)), number(Math.floor((sum(3000) + 2 * sum(2000)) / 1000000))]);
    await f.commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 9999, col: 0, input: "5"}]});
    expect(f.value(0, 1)).toEqual(number(sum(3000) + 5));
    await f.commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 9999, col: 0, input: ""}, {row: 4, col: 0, input: "=SEQUENCE(6000)"}]});
    check([number(sum(6000)), number(2 * sum(2000)), number(sum(6000) + 2 * sum(2000)), number(Math.floor((sum(6000) + 2 * sum(2000)) / 1000000))]);
    await f.commit({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 1});
    expect(f.value(1, 1)).toEqual(number(sum(6000)));
    const loaded = loadWorkbookRuntime(f.runtime.snapshot().document(), options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      for (const col of [1, 2, 6, 8]) expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col})?.value).toEqual(f.value(1, col));
    } finally {loaded.runtime.dispose();}
  } finally {f.runtime.dispose();}
});

it("leaves cycle and spill outcomes unchanged next to a whole-column read", async () => {
  const cells = [{row: 0, col: 0, input: "=B1"}, {row: 0, col: 1, input: "=A1"}, {row: 2, col: 0, input: "=SEQUENCE(4)"}, {row: 4, col: 0, input: "x"}];
  const plain = await fixture(cells), wide = await fixture([...cells, {row: 0, col: 4, input: "=SUM(A:A)"}]);
  try {
    for (const [row, col] of [[0, 0], [0, 1], [2, 0], [3, 0]]) expect(wide.value(row, col)).toEqual(plain.value(row, col));
    expect(wide.value(2, 0)).toMatchObject({type: "#SPILL!"});
  } finally {plain.runtime.dispose(); wide.runtime.dispose();}
});

it("does not change the cost of reads that fit the limits today", async () => {
  const runtime = createWorkbookRuntime({...options, calculationLimits: {maxArrayCells: 100, maxCellReads: 300}}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "1"},
      {row: 0, col: 2, input: "=SUM(A1:A100)"}, {row: 1, col: 2, input: "=SUM(A1:A100)+SUM(A1:A100)+SUM(A1:A100)+SUM(A1:A1)"}]});
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 2})?.value).toEqual(number(1));
    expect(runtime.snapshot().cell("sheet-1", {row: 1, col: 2})?.value).toMatchObject({type: "#CALC!"});
  } finally {runtime.dispose();}
});

it("calculates and edits whole rows like Excel", async () => {
  const f = await fixture([{row: 0, col: 0, input: "a"}, {row: 0, col: 1, input: "1"}, {row: 0, col: 2, input: "4"},
    {row: 4, col: 0, input: "=SUM(1:1)"}, {row: 5, col: 0, input: "=ROWS(2:5)+COLUMNS($1:$1)"}, {row: 6, col: 0, input: "=SUM('Data S'!1:2)"}]);
  try {
    expect([f.value(4, 0), f.value(5, 0), f.value(6, 0)]).toEqual([number(5), number(4 + 16384), number(0)]);
    await f.commit({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "column", operation: "insert", index: 0, count: 1});
    await f.commit({kind: "range.shiftCells", sheetId: "sheet-1", range: {start: {row: 0, col: 3}, end: {row: 0, col: 3}}, axis: "column", operation: "insert"});
    expect([f.input(4, 1), f.input(5, 1)]).toEqual(["=SUM(1:1)", "=ROWS(2:5)+COLUMNS($1:$1)"]);
    await f.commit({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 2});
    expect([f.input(6, 1), f.input(7, 1)]).toEqual(["=SUM(3:3)", "=ROWS(4:7)+COLUMNS($3:$3)"]);
    expect(f.value(6, 1)).toEqual(number(5));
    await f.commit({kind: "range.copy", sourceSheetId: "sheet-1", sourceRange: {start: {row: 6, col: 1}, end: {row: 6, col: 1}}, targetSheetId: "sheet-1", targetStart: {row: 8, col: 5}});
    expect(f.input(8, 5)).toBe("=SUM(5:5)");
    await f.commit({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "delete", index: 2, count: 1});
    expect(f.input(5, 1)).toBe("=SUM(#REF!)");
    await f.commit({kind: "sheet.rename", sheetId: "sheet-2", name: "D2"});
    expect(f.input(7, 1)).toBe("=SUM(D2!1:2)");
    const loaded = loadWorkbookRuntime(f.runtime.snapshot().document(), options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try { expect(loaded.runtime.snapshot().document()).toEqual(f.runtime.snapshot().document()); } finally {loaded.runtime.dispose();}
  } finally {f.runtime.dispose();}
});

it("recalculates whole-column lookups when a value is written below the used rows", async () => {
  const f = await fixture([{row: 0, col: 0, input: "k"}, {row: 0, col: 1, input: "1"},
    {row: 0, col: 4, input: '=MATCH("late",A:A,0)'}, {row: 1, col: 4, input: '=VLOOKUP("late",A:B,2,FALSE)'}, {row: 2, col: 4, input: '=XMATCH("late",A:A)'},
    {row: 3, col: 4, input: '=XLOOKUP("k",A:A,B:B)'}]);
  try {
    expect([0, 1, 2].map(row => f.value(row, 4))).toEqual([0, 1, 2].map(() => expect.objectContaining({type: "#N/A"})));
    expect(f.value(3, 4)).toEqual(number(1));
    await f.commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 50000, col: 0, input: "late"}, {row: 50000, col: 1, input: "7"}]});
    expect([0, 1, 2].map(row => f.value(row, 4))).toEqual([number(50001), number(7), number(50001)]);
    await f.commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "8"}]});
    expect(f.value(3, 4)).toEqual(number(8));
  } finally {f.runtime.dispose();}
});

// Differential seed 6: a tall read's extent may depend only on cells inside its range.
it("gives a live edit and a fresh load the same result when a value is written below a tall range", async () => {
  const calculationLimits = {maxCellReads: 40, maxExpressionSteps: 150, maxArrayCells: 12};
  const runtime = createWorkbookRuntime({rows: 30, cols: 12, calculationLimits, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 10, col: 3, input: "=AVERAGE(A1:C6)"}]});
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 9, col: 0, input: "5"}]});
    expect(runtime.snapshot().cell("sheet-1", {row: 10, col: 3})?.value).toMatchObject({type: "#DIV/0!"});
    const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {calculationLimits, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") loaded.runtime.dispose();
  } finally {runtime.dispose();}
});

it("evaluates whole-column conditional formats and validation rules over the used rows only", async () => {
  const f = await fixture([{row: 0, col: 0, input: "x"}, {row: 1, col: 0, input: "y"}, {row: 2, col: 0, input: "x"}]);
  try {
    await f.commit({kind: "conditionalFormat.create", sheetId: "sheet-1", definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 9, col: 0}}],
      condition: {type: "formula", formula: "=COUNTIF($A:$A,$A1)>1"}, format: {bold: true}}});
    expect([0, 1, 2].map(row => f.runtime.snapshot().format("sheet-1", {row, col: 0}).format?.bold ?? false)).toEqual([true, false, true]);
    await f.commit({kind: "dataValidation.create", sheetId: "sheet-1", definition: {ranges: [{start: {row: 0, col: 2}, end: {row: 9, col: 2}}],
      condition: {kind: "customFormula", formula: "=COUNTIF($C:$C,C1)=1", formulaAnchor: {row: 0, col: 2}}, allowBlank: false, invalidBehavior: "reject"}});
    const write = (row: number, col: number, input: string) => f.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row, col, input}]});
    expect([(await write(0, 2, "a")).status, (await write(1, 2, "b")).status, (await write(2, 2, "a")).status, (await write(5, 6, "other")).status])
      .toEqual(["committed", "committed", "rejected", "committed"]);
  } finally {f.runtime.dispose();}
});

const calc = expect.objectContaining({type: "#CALC!"});
const MAX_ROWS = 1048576;
// Excel 16.114.1, probed 2026-11-02: A1:A3 = a, b, c; B1:B4 = 1, 2, 3, 40.
it("computes conditional SUMPRODUCT over whole columns like Excel and recalculates below the used rows", async () => {
  const f = await fixture([..."abc".split("").map((input, row) => ({row, col: 0, input})), ..."1 2 3 40".split(" ").map((input, row) => ({row, col: 1, input})),
    {row: 0, col: 4, input: '=SUMPRODUCT((A:A="a")*B:B)'}, {row: 1, col: 4, input: '=SUMPRODUCT(--(A1:A5=""))'},
    {row: 2, col: 4, input: '=SUMPRODUCT(--(A:A=""))'}, {row: 3, col: 4, input: '=SUMPRODUCT((A:A<>"a")*(B:B>1)*B:B)'},
    {row: 4, col: 4, input: '=SUMPRODUCT(A:A<>"a")'}, {row: 5, col: 4, input: '=SUMPRODUCT(--(A:A<>"a"),B:B)'}]);
  try {
    const read = () => [0, 1, 2, 3, 4, 5].map(row => f.value(row, 4));
    expect(read()).toEqual([number(1), number(2), number(MAX_ROWS - 3), number(2 + 3 + 40), number(0), number(45)]);
    await f.commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 70000, col: 0, input: "a"}, {row: 70000, col: 1, input: "5"}]});
    expect(read()).toEqual([number(6), number(2), number(MAX_ROWS - 4), number(2 + 3 + 40), number(0), number(45)]);
    const loaded = loadWorkbookRuntime(f.runtime.snapshot().document(), options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      expect([0, 1, 2, 3, 4, 5].map(row => loaded.runtime.snapshot().cell("sheet-1", {row, col: 4})?.value)).toEqual(read());
    } finally {loaded.runtime.dispose();}
  } finally {f.runtime.dispose();}
});

it("counts a spill past the used rows in conditional SUMPRODUCT on load and after an edit", async () => {
  const f = await fixture([{row: 0, col: 0, input: "=SEQUENCE(2000)"}, {row: 0, col: 2, input: "=SUMPRODUCT((A:A>0)*1)"}]);
  try {
    expect(f.value(0, 2)).toEqual(number(2000));
    const loaded = loadWorkbookRuntime(f.runtime.snapshot().document(), options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 2})?.value).toEqual(number(2000));} finally {loaded.runtime.dispose();}
    await f.commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=SEQUENCE(2500)"}]});
    expect(f.value(0, 2)).toEqual(number(2500));
  } finally {f.runtime.dispose();}
});

it("keeps dense results dense: spills, the array limit, & and @", async () => {
  const f = await fixture([{row: 0, col: 0, input: "x"}, {row: 2, col: 0, input: "x"}, {row: 4, col: 0, input: "7"},
    {row: 0, col: 3, input: "=A:A*B:B"}, {row: 0, col: 4, input: '=(A1:A5="")*1'}, {row: 5, col: 5, input: "=@A:A+1"},
    {row: 4, col: 5, input: "=@A:A+1"}, {row: 0, col: 5, input: '=ROWS(A:A&"s")'}, {row: 1, col: 5, input: "=ROWS(-A:A)"}]);
  try {
    // The shared tail row is not a way past maxArrayCells: a million-row result is still too large to spill,
    // and & builds its array densely. A consumer that only asks for the size never needs the rows.
    expect([f.value(0, 3), f.value(0, 5), f.value(1, 5)]).toEqual([calc, calc, number(MAX_ROWS)]);
    expect([0, 1, 2, 3, 4].map(row => f.value(row, 4))).toEqual([0, 1, 0, 1, 0].map(number));
    expect(f.value(4, 5)).toEqual(number(8));
    expect(f.value(5, 5)).toEqual(number(1));
  } finally {f.runtime.dispose();}
});

it("charges the shared tail rows to maxMaterializedCells: two conditions compute, three do not", async () => {
  const f = await fixture([{row: 0, col: 0, input: "a"}, {row: 0, col: 1, input: "5"}, {row: 0, col: 2, input: "b"}, {row: 0, col: 3, input: "c"},
    {row: 0, col: 6, input: '=SUMPRODUCT((A:A="a")*(C:C="b")*B:B)'}, {row: 1, col: 6, input: '=SUMPRODUCT((A:A="a")*(C:C="b")*(D:D="c")*B:B)'}]);
  try {
    expect([f.value(0, 6), f.value(1, 6)]).toEqual([number(5), calc]);
  } finally {f.runtime.dispose();}
});

it("charges exactly the rows a dense evaluation would", async () => {
  // Three whole-column steps (read, compare, multiply) of 1,048,576 rows each.
  const cost = 3 * MAX_ROWS;
  for (const [limit, expected] of [[cost, number(MAX_ROWS - 3)], [cost - 1, calc]] as const) {
    const runtime = createWorkbookRuntime({...options, calculationLimits: {maxMaterializedCells: limit}}, () => {});
    try {
      await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [..."abc".split("").map((input, row) => ({row, col: 0, input})),
        {row: 0, col: 2, input: '=SUMPRODUCT((A:A="")*1)'}]});
      expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 2})?.value).toEqual(expected);
    } finally {runtime.dispose();}
  }
});

it("reads whole-column operands lazily in a compiled shared formula, alone and filled down", async () => {
  const f = await fixture([{row: 0, col: 0, input: "y"}, {row: 1, col: 0, input: "x"}, {row: 3, col: 0, input: "x"},
    {row: 0, col: 2, input: '=MATCH(1,(A:A="x")*1,0)'}, {row: 0, col: 3, input: '=MATCH(1,(A:A="x")*1,0)'}]);
  try {
    expect([f.value(0, 2), f.value(0, 3)]).toEqual([number(2), number(2)]);
    await f.commit({kind: "range.fill", sheetId: "sheet-1", range: {start: {row: 0, col: 2}, end: {row: 3, col: 2}}, options: {direction: "down", kind: "copy"}});
    expect([0, 1, 2, 3].map(row => f.value(row, 2))).toEqual([2, 2, 2, 2].map(number));
    await f.commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 40000, col: 0, input: "x"}, {row: 0, col: 0, input: "x"}]});
    expect([0, 1, 2, 3].map(row => f.value(row, 2))).toEqual([1, 1, 1, 1].map(number));
  } finally {f.runtime.dispose();}
});
