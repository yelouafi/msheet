import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
import {bold, clear, clearFormats, copy, expectConsistent, fillDown, move, redo, resultsAfter, splice, tableAt, undo, write} from "./helpers/spill-sequences";

// Which of two spills that want the same cells shows (owner decision Q1). Every expectation below was probed in
// Excel 16.113.3 on 2026-10-10 (docs/excel-probing.md) except where a test says it is a documented divergence.
// A2 ={1,2} fills A2:B2 and B1 ={10;20} fills B1:B2, so the two meet on B2.
const A2_FIRST = [write("A2", "={1,2}"), write("B1", "={10;20}")];
const A2_SHOWS = {A2: "1[1x2]", B2: "2[c]", B1: "#SPILL!"};
const B1_SHOWS = {B1: "10[2x1]", B2: "20[c]", A2: "#SPILL!"};

it("the spill that was showing keeps the cells and the newcomer is #SPILL!, in both entry orders (Excel 16.113.3 2026-10-10)", async () => {
  await expectConsistent(A2_FIRST);
  expect(await resultsAfter(A2_FIRST)).toEqual(A2_SHOWS);
  const b1First = [A2_FIRST[1], A2_FIRST[0]];
  await expectConsistent(b1First);
  expect(await resultsAfter(b1First)).toEqual(B1_SHOWS);
});

it("the first spill keeps its cells even when the newcomer's anchor is further up and left in row-major order (Excel 16.113.3 2026-10-10)", async () => {
  // D5 ={1,2} fills D5:E5 and E1 ={1;2;3;4;5;6} fills E1:E6; they meet on E5. Row-major order would favour E1.
  const steps = [write("D5", "={1,2}"), write("E1", "={1;2;3;4;5;6}")];
  await expectConsistent(steps);
  expect(await resultsAfter(steps)).toEqual({D5: "1[1x2]", E5: "2[c]", E1: "#SPILL!"});
  const reversed = [steps[1], steps[0]];
  await expectConsistent(reversed);
  expect(await resultsAfter(reversed)).toEqual({E1: "1[6x1]", E2: "2[c]", E3: "3[c]", E4: "4[c]", E5: "5[c]", E6: "6[c]", D5: "#SPILL!"});
});

it("clearing the winner lets the loser spill; entering the cleared formula again makes it the newcomer (Excel 16.113.3 2026-10-10)", async () => {
  const cleared = [...A2_FIRST, clear("A2")];
  await expectConsistent(cleared);
  expect(await resultsAfter(cleared)).toEqual({B1: "10[2x1]", B2: "20[c]"});
  const reentered = [...cleared, write("A2", "={1,2}")];
  await expectConsistent(reentered);
  expect(await resultsAfter(reentered)).toEqual(B1_SHOWS);
  const undone = [...reentered, undo, undo];
  await expectConsistent(undone);
  expect(await resultsAfter(undone)).toEqual(A2_SHOWS);
});

it("entering the winner again with other values keeps its claim; entering the loser again does not win (Excel 16.113.3 2026-10-10)", async () => {
  const winner = [...A2_FIRST, write("A2", "={3,4}")];
  await expectConsistent(winner);
  expect(await resultsAfter(winner)).toEqual({A2: "3[1x2]", B2: "4[c]", B1: "#SPILL!"});
  const loser = [...A2_FIRST, write("B1", "={30;40}")];
  await expectConsistent(loser);
  expect(await resultsAfter(loser)).toEqual(A2_SHOWS);
});

it("a winner that shrinks gives the cell to the loser and is #SPILL! when it grows back (Excel 16.113.3 2026-10-10)", async () => {
  const shrunk = [...A2_FIRST, write("A2", "=1")];
  await expectConsistent(shrunk);
  expect(await resultsAfter(shrunk)).toEqual({A2: "1", B1: "10[2x1]", B2: "20[c]"});
  const regrown = [...shrunk, write("A2", "={1,2}")];
  await expectConsistent(regrown);
  expect(await resultsAfter(regrown)).toEqual(B1_SHOWS);
  const redone = [...regrown, undo, undo, redo];
  await expectConsistent(redone);
  expect(await resultsAfter(redone)).toEqual({A2: "1", B1: "10[2x1]", B2: "20[c]"});
});

it("a spill that grows into cells another showing spill holds is #SPILL! (Excel 16.113.3 2026-10-10)", async () => {
  // E1 ={1;2;3} holds E1:E3. A2 ={1,2} fills A2:B2 and grows to A2:E2, which crosses E2.
  const steps = [write("E1", "={1;2;3}"), write("A2", "={1,2}"), write("A2", "={1,2,3,4,5}")];
  await expectConsistent(steps);
  expect(await resultsAfter(steps)).toEqual({E1: "1[3x1]", E2: "2[c]", E3: "3[c]", A2: "#SPILL!"});
});

it("a spill that is a newcomer to a cell freed together with another is decided by the upper-left anchor (documented divergence from Excel's unsaved order)", async () => {
  // B2 holds a value that blocks both; clearing it frees B2 for two newcomers. Excel decides by its unsaved edit order.
  for (const steps of [[write("B2", "x"), write("A2", "={1,2}"), write("B1", "={10;20}"), clear("B2")],
    [write("B2", "x"), write("B1", "={10;20}"), write("A2", "={1,2}"), clear("B2")]]) {
    await expectConsistent(steps);
    expect(await resultsAfter(steps)).toEqual(B1_SHOWS);
  }
});

it("moving the winner away lets the loser spill, and undoing the move gives the winner its cells back (Excel 16.113.3 2026-10-10)", async () => {
  // Excel's probe also pastes the winner back over the loser's cells; msheet rejects a range move onto a showing spill
  // (invalidRangeMove), so the moved formula can only ever be a newcomer to cells nobody shows.
  const away = [...A2_FIRST, move("A2:B2", "A4")];
  await expectConsistent(away);
  expect(await resultsAfter(away)).toEqual({B1: "10[2x1]", B2: "20[c]", A4: "1[1x2]", B4: "2[c]"});
  const undone = [...away, undo];
  await expectConsistent(undone);
  expect(await resultsAfter(undone)).toEqual(A2_SHOWS);
});

it("a claim moves with its anchor when rows or columns are inserted, including through a reload (Excel keeps the showing spill)", async () => {
  const rows = [...A2_FIRST, splice("row", "insert", 0)];
  await expectConsistent(rows);
  expect(await resultsAfter(rows)).toEqual({A3: "1[1x2]", B3: "2[c]", B2: "#SPILL!"});
  const columns = [...A2_FIRST, splice("column", "insert", 0)];
  await expectConsistent(columns);
  expect(await resultsAfter(columns)).toEqual({B2: "1[1x2]", C2: "2[c]", C1: "#SPILL!"});
  const deleted = [...A2_FIRST, write("A5", "x"), splice("row", "delete", 4)];
  await expectConsistent(deleted);
  expect(await resultsAfter(deleted)).toEqual(A2_SHOWS);
});

it("a circular spill that keeps its shape holds its cells against a newcomer, and a newcomer holds against a circular spill", async () => {
  // B1 ={1;2;3}+B3 reads its own spill: circular, B1:B3 all #CYCLE! (owner decision Q2). A2 ={1,2} meets it on B2.
  const circular = write("B1", "={1;2;3}+B3");
  const circularFirst = [circular, write("A2", "={1,2}")];
  await expectConsistent(circularFirst);
  expect(await resultsAfter(circularFirst)).toEqual({B1: "#CYCLE![3x1]", B2: "#CYCLE![c]", B3: "#CYCLE![c]", A2: "#SPILL!"});
  const circularSecond = [write("A2", "={1,2}"), circular];
  await expectConsistent(circularSecond);
  expect(await resultsAfter(circularSecond)).toEqual({A2: "1[1x2]", B2: "2[c]", B1: "#SPILL!"});
});

it("D5 =SEQUENCE(12,2) keeps its cells against B10 =SEQUENCE(2,3) that a later reader asks for first (the cycle-free case behind seed 83)", async () => {
  // D5 fills D5:E16 and B10 would fill B10:D11, meeting on D10 and D11. F4 =SUM(B9:B13) reads B10, so a recomputation
  // that evaluated in reading order used to give B10 the cells while the live workbook gave them to D5.
  const steps = [write("D5", "=SEQUENCE(12,2)"), write("B10", "=SEQUENCE(2,3)"), write("F4", "=SUM(B9:B13)")];
  await expectConsistent(steps);
  const results = await resultsAfter(steps);
  expect([results.D5, results.E5, results.D10, results.B10, results.F4]).toEqual(["1[12x2]", "2[c]", "11[c]", "#SPILL!", "#SPILL!"]);
});

it("a document that saved the lower-right spill as the winner loads with the upper-left one #SPILL! (the saved spills are the claims)", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 12, formulaFunctionPacks: fullPreset}, () => {});
  try {
    for (const step of A2_FIRST) expect((await runtime.execute(step)).status).toBe("committed");
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const loaded = loadWorkbookRuntime(document, {formulaFunctionPacks: fullPreset}, () => {});
    if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
    try {
      const snapshot = loaded.runtime.snapshot();
      expect(snapshot.cell("sheet-1", {row: 1, col: 0})?.value).toEqual({kind: "number", value: 1});
      expect(snapshot.cell("sheet-1", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 2});
      expect(snapshot.cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "error", type: "#SPILL!"});
    } finally { loaded.runtime.dispose(); }
  } finally { runtime.dispose(); }
});

it("a saved spill that does not belong to a formula is rejected, not silently dropped", async () => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 12, formulaFunctionPacks: fullPreset}, () => {});
  try {
    for (const step of A2_FIRST) expect((await runtime.execute(step)).status).toBe("committed");
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    // B1 is #SPILL! with no spill; give it a claim over B1:B2 although B2 belongs to A2's spill.
    const b1 = document.results.cells["sheet-1"].find((cell: {row: number; col: number}) => cell.row === 0 && cell.col === 1);
    b1.data.spill = {kind: "anchor", height: 2, width: 1};
    const rejected = loadWorkbookRuntime(document, {formulaFunctionPacks: fullPreset}, () => {});
    expect(rejected.status).toBe("rejected");
    // A claim on a cell with no authored formula at all is rejected too.
    const orphan = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    orphan.results.cells["sheet-1"].push({row: 9, col: 9, data: {value: 1, spill: {kind: "anchor", height: 1, width: 2}}},
      {row: 9, col: 10, data: {value: 2, spill: {kind: "child", anchor: {row: 9, col: 9}}}});
    expect(loadWorkbookRuntime(orphan, {formulaFunctionPacks: fullPreset}, () => {}).status).toBe("rejected");
  } finally { runtime.dispose(); }
});

it("a spill formula pasted over the winner is a newcomer, unlike one typed into it (Excel 16.113.3 2026-10-10: only a re-entered formula keeps its claim)", async () => {
  // E10 ={5,6} is copied onto A2. Pasted, A2 holds nothing and loses the tie to the upper-left B1; typed, it keeps B2.
  const source = write("E10", "={5,6}");
  const pasted = [...A2_FIRST, source, {kind: "range.copy" as const, sourceSheetId: "sheet-1", sourceRange: {start: {row: 9, col: 4}, end: {row: 9, col: 4}},
    targetSheetId: "sheet-1", targetStart: {row: 1, col: 0}}];
  await expectConsistent(pasted);
  expect(await resultsAfter(pasted)).toEqual({B1: "10[2x1]", B2: "20[c]", A2: "#SPILL!", E10: "5[1x2]", F10: "6[c]"});
  const typed = [...A2_FIRST, source, write("A2", "={5,6}")];
  await expectConsistent(typed);
  expect(await resultsAfter(typed)).toEqual({A2: "5[1x2]", B2: "6[c]", B1: "#SPILL!", E10: "5[1x2]", F10: "6[c]"});
});

it("a circular spill that grows over a newcomer's cells in the same command is #SPILL! (seed 1387 shape)", async () => {
  // D5 =UNIQUE(A5:F14) reads its own range, so it is circular and its size follows what C7 =SEQUENCE(3,3) shows there:
  // with C7 it would span D5:I8 over C7's D7:E8, without C7 one row. No answer is stable for D5 as the owner of those
  // cells, but C7 showing holds D7:E8, and that holding is what a reload of the saved document finds.
  const steps = [write("D5", "=UNIQUE(A5:F14)"), write("C7", "=SEQUENCE(3,3)")];
  await expectConsistent(steps);
  expect(await resultsAfter(steps)).toEqual({D5: "#SPILL!", C7: "1[3x3]", D7: "2[c]", E7: "3[c]", C8: "4[c]", D8: "5[c]", E8: "6[c]", C9: "7[c]", D9: "8[c]", E9: "9[c]"});
});

it("a winner typed again keeps its claim when the workbook has a table, which takes cell writes through another path", async () => {
  const withTable = (steps: typeof A2_FIRST) => [tableAt("H20", "I22", "Far"), ...steps];
  const winner = withTable([...A2_FIRST, write("A2", "={3,4}")]);
  await expectConsistent(winner);
  expect(await resultsAfter(winner)).toMatchObject({A2: "3[1x2]", B2: "4[c]", B1: "#SPILL!"});
});

// What does not release a claim (Excel 16.113.3 2026-10-10, scratchpad cases c5/c6): the winner A2 keeps B2 through formatting,
// an automatic rewrite of its formula, an edit of what it references and a different formula typed into it.
it("the winner keeps its cells through formatting, automatic reference rewrites and edits of its precedents (Excel 16.113.3 2026-10-10)", async () => {
  const formatted = [...A2_FIRST, bold("A2"), clearFormats("A2")];
  await expectConsistent(formatted);
  expect(await resultsAfter(formatted)).toEqual(A2_SHOWS);
  const precedent = [write("H10", "1"), write("A2", "={1,2}+H10"), write("B1", "={10;20}"), write("H10", "5")];
  await expectConsistent(precedent);
  expect(await resultsAfter(precedent)).toMatchObject({A2: "6[1x2]", B2: "7[c]", B1: "#SPILL!"});
  const movedPrecedent = [write("H10", "1"), write("A2", "={1,2}+H10"), write("B1", "={10;20}"), move("H10", "J10")];
  await expectConsistent(movedPrecedent);
  expect(await resultsAfter(movedPrecedent)).toMatchObject({A2: "2[1x2]", B2: "3[c]", B1: "#SPILL!", J10: "1"});
  const retyped = [...A2_FIRST, write("A2", "=COLUMN(C1:D1)")];
  await expectConsistent(retyped);
  expect(await resultsAfter(retyped)).toEqual({A2: "3[1x2]", B2: "4[c]", B1: "#SPILL!"});
});

it("the winner keeps its cells when a sheet, a name or a table it uses is renamed (automatic rewrites are not placements)", async () => {
  const sheet = [{kind: "sheet.create" as const, name: "Other"}, write("A1", "1", "sheet-2"), write("A2", "={1,2}+Other!A1"), write("B1", "={10;20}"),
    {kind: "sheet.rename" as const, sheetId: "sheet-2", name: "Renamed"}];
  await expectConsistent(sheet);
  expect(await resultsAfter(sheet)).toMatchObject({A2: "2[1x2]", B2: "3[c]", B1: "#SPILL!"});
  const named = [write("H10", "1"), {kind: "name.setRange" as const, name: "Rate", sheetId: "sheet-1", start: {row: 9, col: 7}, end: {row: 9, col: 7}}, write("A2", "=SEQUENCE(1,2,Rate)"),
    write("B1", "={10;20}"), {kind: "name.rename" as const, name: "Rate", newName: "Rate2"}];
  await expectConsistent(named);
  expect(await resultsAfter(named)).toMatchObject({A2: "1[1x2]", B2: "2[c]", B1: "#SPILL!"});
  const table = [tableAt("H20", "I22", "Far"), write("A2", "={1,2}+ROWS(Far[#All])"), write("B1", "={10;20}"),
    {kind: "table.rename" as const, tableId: "table-1", name: "Farther"}];
  await expectConsistent(table);
  expect(await resultsAfter(table)).toMatchObject({A2: "4[1x2]", B2: "5[c]", B1: "#SPILL!"});
});

it("deleting a sheet the winner reads turns it into #REF!, which holds nothing, so the loser spills", async () => {
  const steps = [{kind: "sheet.create" as const, name: "Other"}, write("A1", "1", "sheet-2"), write("A2", "={1,2}+Other!A1"), write("B1", "={10;20}"),
    {kind: "sheet.delete" as const, sheetId: "sheet-2"}];
  await expectConsistent(steps);
  expect(await resultsAfter(steps)).toEqual({A2: "#REF!", B1: "10[2x1]", B2: "20[c]"});
});

it("a pasted formula identical to the winner's keeps its claim, a different one is a newcomer (Excel 16.113.3 2026-10-10)", async () => {
  // The source is bold so that the paste is a change although the formula is the same.
  const identical = [...A2_FIRST, write("E10", "={1,2}"), bold("E10"), copy("E10", "A2")];
  await expectConsistent(identical);
  expect(await resultsAfter(identical)).toEqual({...A2_SHOWS, E10: "1[1x2]", F10: "2[c]"});
  const different = [...A2_FIRST, write("E10", "={5,6}"), copy("E10", "A2")];
  await expectConsistent(different);
  expect(await resultsAfter(different)).toEqual({B1: "10[2x1]", B2: "20[c]", A2: "#SPILL!", E10: "5[1x2]", F10: "6[c]"});
});

it("fill that changes the anchor's formula makes it a newcomer, fill with the same formula keeps the claim", async () => {
  // A3 ={1,2} fills A3:B3 and B2 ={10;20} fills B2:B3, so they meet on B3. A2 ={5,6} cannot spill over the formula in B2.
  const base = [write("A3", "={1,2}"), write("B2", "={10;20}"), write("A2", "={5,6}")];
  await expectConsistent(base);
  const changed = [...base, fillDown("A2:A3")];
  await expectConsistent(changed);
  expect(await resultsAfter(changed)).toEqual({A2: "#SPILL!", B2: "10[2x1]", B3: "20[c]", A3: "#SPILL!"});
  // Filling a bold A3 ={1,2} down over A4 ={1,2}'s neighbour changes only formatting: the winner keeps B3.
  const same = [write("A3", "={1,2}"), write("B2", "={10;20}"), bold("A3"), fillDown("A3:A4")];
  await expectConsistent(same);
  expect(await resultsAfter(same)).toMatchObject({A3: "1[1x2]", B3: "2[c]", B2: "#SPILL!"});
});

it("a duplicated sheet shows the same winners as its source", async () => {
  const steps = [...A2_FIRST, {kind: "sheet.duplicate" as const, sheetId: "sheet-1", beforeSheetId: null}];
  await expectConsistent(steps);
  expect(await resultsAfter(steps, "sheet-2")).toEqual(A2_SHOWS);
});

it("a claim moves up when rows or columns are deleted above or left of both anchors", async () => {
  const rows = [write("A5", "={1,2}"), write("B4", "={10;20}"), write("A1", "x"), splice("row", "delete", 0)];
  await expectConsistent(rows);
  expect(await resultsAfter(rows)).toEqual({A4: "1[1x2]", B4: "2[c]", B3: "#SPILL!"});
  const columns = [write("D2", "={1,2}"), write("E1", "={10;20}"), write("A1", "x"), splice("column", "delete", 0)];
  await expectConsistent(columns);
  expect(await resultsAfter(columns)).toEqual({C2: "1[1x2]", D2: "2[c]", D1: "#SPILL!"});
});

it("a pasted copy of a spill formula is a newcomer to a circular spill's claim (seed 1387 shape, entered by copy)", async () => {
  // As the seed 1387 case, but C7 gets its formula by copying A20: the restart ranks D5 against what the first run showed.
  const steps = [write("D5", "=UNIQUE(A5:F14)"), write("A20", "=SEQUENCE(3,3)"), copy("A20", "C7")];
  await expectConsistent(steps);
  expect(await resultsAfter(steps)).toMatchObject({D5: "#SPILL!", C7: "1[3x3]", E9: "9[c]"});
});

it("a different formula moved onto the winner is a newcomer", async () => {
  const steps = [...A2_FIRST, write("E10", "={5,6}"), move("E10:F10", "A2")];
  await expectConsistent(steps);
  expect(await resultsAfter(steps)).toEqual({B1: "10[2x1]", B2: "20[c]", A2: "#SPILL!"});
});
