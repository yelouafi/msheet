import {expect, it, vi, afterEach} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, loadPreparedWorkbookRuntime, prepareWorkbookLoad,
  preparedWorkbookLoadDocument, startLoadWorkbookRuntime, validateWorkbookDocument, validateWorkbookDocumentReader, type WorkbookSnapshot, type WorkbookRecalculationInput} from "../index";

const onError = (error: unknown) => {throw error;};
const options = {formulaFunctionPacks: FORMULA_FUNCTION_PACKS};
function replay(document: ReturnType<WorkbookSnapshot["document"]>): WorkbookRecalculationInput {
  const {results, ...authored} = document;
  const {cells, pivots, ...metadata} = results;
  return JSON.parse(JSON.stringify({kind: "authored-recalculation", authored, replay: {...metadata,
    spillClaims: Object.fromEntries(Object.entries(cells).map(([id, values]) => [id, values.flatMap(cell =>
      cell.data.spill?.kind === "anchor" ? [{row: cell.row, col: cell.col,
        data: {height: cell.data.spill.height, width: cell.data.spill.width}}] : [])])),
    pivots: Object.fromEntries(Object.entries(pivots).map(([id, value]) => [id, {
      sourceSnapshot: value.sourceSnapshot, definitionSnapshot: value.definitionSnapshot, locale: value.locale,
      sourceRevision: value.sourceRevision, resultRevision: value.resultRevision,
    }])),
  }}));
}
afterEach(() => vi.useRealTimers());

it("replays distinct volatile evaluations, cycles and held spills, then supports dependency edits and exact history", async () => {
  vi.useFakeTimers({toFake: ["Date"]});
  vi.setSystemTime(1704196800000);
  const source = createWorkbookRuntime({...options, rows: 20, cols: 12}, onError);
  try {
    for (const writes of [
      [{row: 1, col: 0, input: "={1,2}"}],
      [{row: 0, col: 1, input: "={10;20}"}],
      [{row: 0, col: 4, input: "=RAND()"}, {row: 1, col: 4, input: "=NOW()"}],
      [{row: 3, col: 0, input: "7"}, {row: 3, col: 1, input: '=INDIRECT("A4")*2'},
        {row: 5, col: 0, input: "=B6"}, {row: 5, col: 1, input: "=A6"}],
    ]) expect(await source.execute({kind: "cells.write", sheetId: "sheet-1", writes})).toMatchObject({status: "committed"});
    vi.setSystemTime(1704304800000);
    expect(await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 4, input: "=TODAY()"}]})).toMatchObject({status: "committed"});
    const expected = source.snapshot().document(), input = replay(expected), prepared = prepareWorkbookLoad(input, options);
    if (prepared.status !== "prepared") throw Error(prepared.message);
    expect(prepared.report).toMatchObject({resultsCompared: false, changedCells: 0, changedPivots: 0, changedFilterRows: 0, resourceErrors: 0});
    expect(preparedWorkbookLoadDocument(prepared.prepared)).toEqual(expected);
    const loaded = loadPreparedWorkbookRuntime(prepared.prepared, {}, onError);
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(() => loadPreparedWorkbookRuntime(prepared.prepared, {}, onError)).toThrow("unused prepared workbook load");
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 2});
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "error", type: "#SPILL!"});
      const edited = await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 3, col: 0, input: "11"}]});
      if (edited.status !== "committed") throw Error(edited.status);
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 3, col: 1})?.value).toEqual({kind: "number", value: 22});
      const after = loaded.runtime.snapshot().document();
      expect(await loaded.runtime.restore(edited.commit.history, "undo")).toMatchObject({status: "committed"});
      expect(loaded.runtime.snapshot().document()).toEqual(expected);
      expect(await loaded.runtime.restore(edited.commit.history, "redo")).toMatchObject({status: "committed"});
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      const reopened = loadWorkbookRuntime(replay(after), options, onError);
      if (reopened.status !== "loaded") throw Error(reopened.message);
      try {expect(reopened.runtime.snapshot().document()).toEqual(after);} finally {reopened.runtime.dispose();}
    } finally {loaded.runtime.dispose();}
  } finally {source.dispose();}
});

it("reports resource limits without claiming saved value agreement and captures load limits before adoption", async () => {
  const source = createWorkbookRuntime({...options, rows: 10, cols: 4}, onError);
  try {
    await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "1"}, {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "3"}, {row: 0, col: 1, input: "=SUM(A1:A3)"},
    ]});
    const calculationLimits = {maxCellReads: 1}, prepared = prepareWorkbookLoad(replay(source.snapshot().document()), {...options, calculationLimits});
    if (prepared.status !== "prepared") throw Error(prepared.message);
    calculationLimits.maxCellReads = 1000;
    expect(prepared.report).toMatchObject({resultsCompared: false, changedCells: 0, resourceErrors: 1,
      samples: [{sheetId: "sheet-1", row: 0, col: 1, reason: "resourceLimit"}]});
    const loaded = loadPreparedWorkbookRuntime(prepared.prepared, {}, onError);
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "error", type: "#CALC!"});
      const edited = await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "4"}]});
      expect(edited).toMatchObject({status: "committed"});
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "error", type: "#CALC!"});
    } finally {loaded.runtime.dispose();}
  } finally {source.dispose();}
});

it.each(["unknown", "old-results", "owner", "coordinate", "duplicate", "dimensions", "evaluations"])("rejects malformed replay %s before producing a prepared capability", async scenario => {
  const source = createWorkbookRuntime({rows: 5, cols: 5}, onError);
  try {
    await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "={1,2}"}]});
    const input = replay(source.snapshot().document()) as any, claims = input.replay.spillClaims["sheet-1"];
    if (scenario === "unknown") input.extra = true;
    if (scenario === "old-results") input.replay.cells = {};
    if (scenario === "owner") claims[0].row = 1;
    if (scenario === "coordinate") claims[0].row = 5;
    if (scenario === "duplicate") claims.push(claims[0]);
    if (scenario === "dimensions") claims[0].data.height = 0;
    if (scenario === "evaluations") input.replay.formulaEvaluations["sheet-1"] = [];
    expect(prepareWorkbookLoad(input, {})).toMatchObject({status: "rejected", code: "invalidDocument"});
    expect(source.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 2});
  } finally {source.dispose();}
});

it("drops invalid overlapping or out-of-grid claim rectangles through the existing diagnostic policy", async () => {
  const source = createWorkbookRuntime({rows: 5, cols: 5}, onError);
  try {
    await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "={1,2}"}, {row: 1, col: 0, input: "={3,4}"},
    ]});
    const input = replay(source.snapshot().document()) as any;
    input.replay.spillClaims["sheet-1"][0].data.height = 2;
    const overlapping = prepareWorkbookLoad(input, {});
    if (overlapping.status !== "prepared") throw Error(overlapping.message);
    expect(overlapping.report).toMatchObject({resultsCompared: false, droppedClaimCells: 6});
    input.replay.spillClaims["sheet-1"][0].data.height = 10;
    input.replay.spillClaims["sheet-1"].pop();
    const outside = prepareWorkbookLoad(input, {});
    if (outside.status !== "prepared") throw Error(outside.message);
    expect(outside.report.droppedClaimCells).toBe(20);
  } finally {source.dispose();}
});

it("cancels cooperative authored replay without constructing a runtime", async () => {
  const source = createWorkbookRuntime({}, onError);
  const load = startLoadWorkbookRuntime(replay(source.snapshot().document()), {preparationScheduler: async () => {}}, onError);
  load.cancel();
  expect(await load.result).toMatchObject({status: "rejected", code: "loadCancelled"});
  source.dispose();
});


it("keeps full-document validation separate from authored replay preparation", () => {
  const source = createWorkbookRuntime({}, onError);
  try {
    const input = replay(source.snapshot().document());
    expect(prepareWorkbookLoad(input, {})).toMatchObject({status: "prepared"});
    expect(validateWorkbookDocument(input)).toMatchObject({status: "rejected", code: "invalidDocument"});
    expect(validateWorkbookDocumentReader(input)).toMatchObject({status: "rejected", code: "invalidDocument"});
  } finally {source.dispose();}
});

it("preserves public blank reads, annotations and later formula dependencies after clearing formatted content", async () => {
  const source = createWorkbookRuntime({rows: 8, cols: 4}, onError);
  try {
    await source.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "7"}, {row: 0, col: 1, input: "=A1+1"},
    ]});
    await source.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 0, col: 0, format: {bold: true}}]});
    await source.execute({kind: "cells.annotate", sheetId: "sheet-1", writes: [{row: 0, col: 0, note: {author: "Ada", text: "Keep"}}]});
    expect(await source.execute({kind: "cells.clearContent", sheetId: "sheet-1", ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]})).toMatchObject({status: "committed"});
    const before = source.snapshot(), loaded = loadWorkbookRuntime(replay(before.document()), {}, onError);
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 0})).toEqual(before.cell("sheet-1", {row: 0, col: 0}));
      expect(loaded.runtime.snapshot().document().sheets["sheet-1"].cells).toEqual(before.document().sheets["sheet-1"].cells);
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 1});
      const edited = await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "11"}]});
      if (edited.status !== "committed") throw Error(edited.status);
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 12});
      expect(await loaded.runtime.restore(edited.commit.history, "undo")).toMatchObject({status: "committed"});
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 0})).toEqual(before.cell("sheet-1", {row: 0, col: 0}));
      expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 1});
    } finally {loaded.runtime.dispose();}
  } finally {source.dispose();}
});
