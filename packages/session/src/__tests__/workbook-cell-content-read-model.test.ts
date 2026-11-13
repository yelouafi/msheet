import {expect, it} from "vitest";
import {createWorkbookSession, getWorkbookCellReadModels, getWorkbookCenterAcrossRunFacts, getWorkbookCellReadModel} from "../runtime";

it("reads effective content from a snapshot, including invisible content and formatted blanks", async () => {
  const session = createWorkbookSession({rows: 3, cols: 5}, error => {throw error;});
  const sheetId = "sheet-1", bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 4}};
  try {
    const result = await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.formatRanges", sheetId, ranges: [{start: bounds.topLeft, end: bounds.bottomRight}], format: {align: "centerAcrossSelection"}},
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: '=""'}, {row: 0, col: 1, input: "42"}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 1, format: {displayFormat: ";;;"}}]},
      {kind: "cells.merge", sheetId, range: {start: {row: 0, col: 3}, end: {row: 0, col: 4}}, mode: "all", coveredContent: "discard"},
      {kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 0, col: 2}, end: {row: 0, col: 2}}],
        condition: {type: "formula", formula: "=TRUE"}, format: {align: "left"}}},
    ]});
    expect(result.status).toBe("committed");
    const snapshot = session.snapshot(), content = getWorkbookCellReadModels(snapshot, bounds, sheetId);
    expect(content).toHaveLength(4);
    expect(content.map(model => [model.coord.col, model.hasContent, model.centerAcrossSelection, model.isMerged, model.display.text]))
      .toEqual([[0, true, true, false, ""], [1, true, true, false, ""], [2, false, false, false, ""], [3, false, true, true, ""]]);
    expect(getWorkbookCellReadModels(snapshot, bounds)).toEqual(content);
    expect(content[2].cell?.format?.align).toBe("left");
    expect(snapshot.workbook.cell(sheetId, {row: 0, col: 2})?.format?.align).toBe("centerAcrossSelection");
    expect(getWorkbookCellReadModels(snapshot, bounds, sheetId)).toBe(content);
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "changed"}]})).status).toBe("committed");
    const changed = getWorkbookCellReadModels(session.snapshot(), bounds, sheetId);
    expect(changed).toHaveLength(4); expect(changed[0].display.text).toBe("changed");
    expect(content[0].display.text).toBe("");
    expect(() => getWorkbookCellReadModels(snapshot, {...bounds, bottomRight: {row: 0, col: 5}}, sheetId))
      .toThrow("Cell read is outside its worksheet.");
  } finally {session.dispose();}
});

it("projects lean run facts cell by cell from effective content, including covered merge cells", async () => {
  const session = createWorkbookSession({rows: 2, cols: 8}, error => {throw error;});
  const sheetId = "sheet-1", bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 7}};
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.formatRanges", sheetId, ranges: [{start: bounds.topLeft, end: bounds.bottomRight}], format: {align: "centerAcrossSelection"}},
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: '=\"\"'}, {row: 0, col: 1, input: "42"},
        {row: 1, col: 0, input: "12"}, {row: 1, col: 1, input: "8"}]},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 1, format: {displayFormat: ";;;"}},
        {row: 0, col: 5, format: {wrapStyle: "clip"}}]},
      {kind: "cells.merge", sheetId, range: {start: {row: 0, col: 3}, end: {row: 0, col: 4}}, mode: "all", coveredContent: "discard"},
      {kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 0, col: 2}, end: {row: 0, col: 2}}],
        condition: {type: "formula", formula: "=TRUE"}, format: {align: "left"}}},
      {kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}],
        condition: {type: "dataBar", color: "#ff0000"}, format: {}}},
      {kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}],
        condition: {type: "iconSet", iconSet: "3Arrows", thresholds: [{type: "percent", value: 33}, {type: "percent", value: 67}]}, format: {}}},
    ]})).status).toBe("committed");
    const snapshot = session.snapshot(), workbook = snapshot.workbook;
    const sparse = getWorkbookCenterAcrossRunFacts({...workbook,
      referenceCells: () => {throw new Error("Run facts must not read dense content");},
      pivotCellStyles: () => {throw new Error("Run facts must not read pivot styles");},
    }, sheetId, bounds);
    expect(sparse).toHaveLength(15);
    const lean = Array.from({length: 16}, (_, index) => {
      const row = Math.floor(index / 8), col = index % 8;
      return sparse.find(fact => fact.row === row && fact.col === col)
        ?? {row, col, centerAcrossSelection: false, hasContent: false, isMerged: false};
    });
    expect(lean).toHaveLength(16);
    expect(lean.map(fact => [fact.row, fact.col, fact.centerAcrossSelection, fact.hasContent, fact.isMerged]))
      .toEqual([[0, 0, true, true, false], [0, 1, true, true, false], [0, 2, false, false, false],
        [0, 3, true, false, true], [0, 4, true, false, true], [0, 5, true, false, false],
        [0, 6, true, false, false], [0, 7, true, false, false], [1, 0, true, true, false],
        [1, 1, true, true, false], [1, 2, true, false, false], [1, 3, true, false, false],
        [1, 4, true, false, false], [1, 5, true, false, false], [1, 6, true, false, false], [1, 7, true, false, false]]);
    const dense = getWorkbookCellReadModels(snapshot, bounds);
    expect(dense).toHaveLength(15);
    for (const fact of lean) {
      const model = dense.find(model => model.coord.row === fact.row && model.coord.col === fact.col)
        ?? getWorkbookCellReadModel(snapshot, fact);
      expect(fact).toEqual({row: fact.row, col: fact.col, centerAcrossSelection: model.centerAcrossSelection,
        hasContent: model.hasContent, isMerged: model.isMerged});
    }
    expect(getWorkbookCenterAcrossRunFacts(workbook, sheetId, {topLeft: {row: 0, col: 4}, bottomRight: {row: 0, col: 4}}))
      .toEqual([{row: 0, col: 4, centerAcrossSelection: true, hasContent: false, isMerged: true}]);
    expect(dense[4].cell?.format?.wrapStyle).toBe("clip");
    expect(dense[7].cell?.format?.dataBar).toBeDefined();
    expect(dense[8].cell?.format?.iconSet).toBeDefined();
    expect(() => getWorkbookCenterAcrossRunFacts(workbook, sheetId, {...bounds, bottomRight: {row: 1, col: 8}}))
      .toThrow("Cell read is outside its worksheet.");
  } finally {session.dispose();}
});

it("includes spill-child content in sparse run facts and clears it with exact history", async () => {
  const session = createWorkbookSession({rows: 3, cols: 3}, error => {throw error;});
  const sheetId = "sheet-1", bounds = {topLeft: {row: 1, col: 0}, bottomRight: {row: 1, col: 2}};
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.formatRanges", sheetId, ranges: [{start: bounds.topLeft, end: bounds.bottomRight}], format: {align: "centerAcrossSelection"}},
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "={1;2}"}, {row: 1, col: 0, input: "owner"}]},
    ]})).status).toBe("committed");
    const spilled = session.snapshot().workbook.document();
    expect(getWorkbookCenterAcrossRunFacts(session.snapshot().workbook, sheetId, bounds)).toEqual([
      {row: 1, col: 0, centerAcrossSelection: true, hasContent: true, isMerged: false},
      {row: 1, col: 1, centerAcrossSelection: true, hasContent: true, isMerged: false},
      {row: 1, col: 2, centerAcrossSelection: true, hasContent: false, isMerged: false},
    ]);
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})).toMatchObject({
      value: {kind: "number", value: 2}, spill: {kind: "child", anchor: {row: 0, col: 1}},
    });
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: ""}]})).status).toBe("committed");
    const cleared = session.snapshot().workbook.document();
    expect(getWorkbookCenterAcrossRunFacts(session.snapshot().workbook, sheetId, bounds)).toEqual([
      {row: 1, col: 0, centerAcrossSelection: true, hasContent: true, isMerged: false},
      {row: 1, col: 1, centerAcrossSelection: true, hasContent: false, isMerged: false},
      {row: 1, col: 2, centerAcrossSelection: true, hasContent: false, isMerged: false},
    ]);
    expect(await session.undo()).toMatchObject({status: "committed"});
    expect(session.snapshot().workbook.document()).toEqual(spilled);
    expect(await session.redo()).toMatchObject({status: "committed"});
    expect(session.snapshot().workbook.document()).toEqual(cleared);
  } finally {session.dispose();}
});

it("matches generated pivot content without reading pivot cell styles", async () => {
  const session = createWorkbookSession({rows: 12, cols: 8}, error => {throw error;});
  const sheetId = "sheet-1", bounds = {topLeft: {row: 5, col: 5}, bottomRight: {row: 8, col: 6}};
  try {
    expect((await session.pasteText("Region\tSales\nEast\t10\nWest\t20")).status).toBe("committed");
    expect((await session.execute({kind: "pivot.create", name: "Report", sheetId, anchor: bounds.topLeft,
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}},
        fieldIds: ["region", "sales"], refreshPolicy: "manual"},
      definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [],
        measures: [{id: "sales", sourceFieldId: "sales", caption: "Sales", summarizeBy: "sum"}]},
    })).status).toBe("committed");
    const snapshot = session.snapshot();
    const lean = getWorkbookCenterAcrossRunFacts({...snapshot.workbook,
      pivotCellStyles: () => {throw new Error("Run facts must not read pivot styles");},
    }, sheetId, bounds);
    const dense = getWorkbookCellReadModels(snapshot, bounds);
    expect(lean).toHaveLength(8); expect(dense).toHaveLength(8);
    expect(dense.map(model => model.cell?.value)).toEqual(["Region", "Sales", "East", {kind: "number", value: 10}, "West", {kind: "number", value: 20}, "Grand Total", {kind: "number", value: 30}]);
    expect(lean.map(fact => [fact.hasContent, fact.centerAcrossSelection, fact.isMerged]))
      .toEqual([[true, false, false], [true, false, false], [true, false, false], [true, false, false],
        [true, false, false], [true, false, false], [true, false, false], [true, false, false]]);
    expect(lean).toEqual(dense.map(model => ({row: model.coord.row, col: model.coord.col,
      centerAcrossSelection: model.centerAcrossSelection, hasContent: model.hasContent, isMerged: model.isMerged})));
  } finally {session.dispose();}
});


it("omits default run facts and reads follower alignment without unrelated effective formatting", async () => {
  const session = createWorkbookSession({rows: 2, cols: 6}, error => {throw error;});
  const sheetId = "sheet-1", bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 5}};
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 2}}],
        format: {align: "centerAcrossSelection", wrapStyle: "clip"}},
      {kind: "cells.write", sheetId, writes: [{row: 1, col: 3, input: '=\"\"'}]},
      {kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: bounds.topLeft, end: bounds.bottomRight}],
        condition: {type: "formula", formula: "=TRUE"}, format: {bold: true}}},
    ]})).status).toBe("committed");
    const snapshot = session.snapshot(), workbook = snapshot.workbook;
    const facts = getWorkbookCenterAcrossRunFacts({...workbook,
      format: () => {throw new Error("Unrelated effective formatting must not be read");},
      formats: () => {throw new Error("Unrelated effective formatting must not be read");},
    }, sheetId, bounds);
    expect(facts).toEqual([
      {row: 0, col: 0, centerAcrossSelection: true, hasContent: false, isMerged: false},
      {row: 0, col: 1, centerAcrossSelection: true, hasContent: false, isMerged: false},
      {row: 0, col: 2, centerAcrossSelection: true, hasContent: false, isMerged: false},
      {row: 1, col: 3, centerAcrossSelection: false, hasContent: true, isMerged: false},
    ]);
    const dense = getWorkbookCellReadModels(snapshot, bounds);
    expect(dense).toHaveLength(12);
    expect(dense.map(model => [model.centerAcrossSelection, model.hasContent, model.isMerged])).toEqual([
      [true, false, false], [true, false, false], [true, false, false], [false, false, false], [false, false, false], [false, false, false],
      [false, false, false], [false, false, false], [false, false, false], [false, true, false], [false, false, false], [false, false, false],
    ]);
  } finally {session.dispose();}
});


it("rejects CF centre-across and preserves sparse facts and published state", async () => {
  const session = createWorkbookSession({rows: 1, cols: 3}, error => {throw error;});
  const sheetId = "sheet-1", bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 2}};
  try {
    expect((await session.execute({kind: "cells.format", sheetId,
      writes: [{row: 0, col: 0, format: {align: "centerAcrossSelection"}}]})).status).toBe("committed");
    const before = session.snapshot().workbook.document();
    expect((await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: bounds.topLeft, end: bounds.bottomRight}],
      condition: {type: "formula", formula: "=TRUE"}, format: {align: "centerAcrossSelection"},
    }})).status).toBe("rejected");
    const snapshot = session.snapshot();
    expect(snapshot.workbook.document()).toEqual(before);
    expect(snapshot.workbook.sheet(sheetId).conditionalFormats).toEqual([]);
    expect(getWorkbookCenterAcrossRunFacts(snapshot.workbook, sheetId, bounds)).toEqual([
      {row: 0, col: 0, centerAcrossSelection: true, hasContent: false, isMerged: false},
    ]);
    const dense = getWorkbookCellReadModels(snapshot, bounds);
    expect(dense).toHaveLength(3);
    expect(dense.map(model => model.centerAcrossSelection)).toEqual([true, false, false]);
  } finally {session.dispose();}
});


it("ignores merges outside the requested block and projects covered cells from an outside anchor", async () => {
  const session = createWorkbookSession({rows: 20, cols: 12}, error => {throw error;});
  const sheetId = "sheet-1", bounds = {topLeft: {row: 1, col: 1}, bottomRight: {row: 1, col: 3}};
  try {
    expect((await session.execute({kind: "workbook.batch", commands: [
      {kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 3}}],
        format: {align: "centerAcrossSelection"}},
      {kind: "cells.format", sheetId, writes: [{row: 0, col: 2, format: {align: "centerAcrossSelection"}}]},
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: '=""'}]},
      {kind: "cells.merge", sheetId, range: {start: {row: 0, col: 2}, end: {row: 1, col: 2}}, mode: "all", coveredContent: "discard"},
    ]})).status).toBe("committed");
    const expected = [
      {row: 1, col: 1, centerAcrossSelection: true, hasContent: false, isMerged: false},
      {row: 1, col: 2, centerAcrossSelection: true, hasContent: true, isMerged: true},
      {row: 1, col: 3, centerAcrossSelection: true, hasContent: false, isMerged: false},
    ];
    expect(getWorkbookCenterAcrossRunFacts(session.snapshot().workbook, sheetId, bounds)).toEqual(expected);
    for (const row of [4, 8, 12, 16]) {
      expect((await session.execute({kind: "cells.merge", sheetId,
        range: {start: {row, col: 8}, end: {row, col: 10}}, mode: "all", coveredContent: "discard"})).status).toBe("committed");
    }
    const published = session.snapshot();
    expect(Object.keys(published.workbook.sheet(sheetId).merges ?? {})).toHaveLength(5);
    expect(getWorkbookCenterAcrossRunFacts(published.workbook, sheetId, bounds)).toEqual(expected);
    expect(getWorkbookCellReadModel(published, {row: 1, col: 2})).toMatchObject({
      anchor: {row: 0, col: 2}, hasContent: true, centerAcrossSelection: true, isMerged: true, isCovered: true,
    });
    expect(session.snapshot()).toBe(published);
  } finally {session.dispose();}
});
