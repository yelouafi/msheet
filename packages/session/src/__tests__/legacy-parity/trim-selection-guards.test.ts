import {expect, it, vi} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../../workbook-session";
import {getWorkbookTrimWhitespaceReadModel} from "../../workbook-trim-whitespace";
const sheetId = "sheet-1";
it("disables the original oversized selection and rejects negative selection and direct trim commands", async () => {
  const session = createWorkbookSession({rows: 1001, cols: 101}, () => {});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "  keep  "}]});
    const large = {start: {row: 0, col: 0}, end: {row: 1000, col: 100}}, negative = {start: {row: -1, col: 0}, end: {row: 0, col: 0}};
    session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [large]}); await session.clearHistory();
    const before = session.snapshot(), notify = vi.fn(), stop = session.subscribe(notify);
    expect(getWorkbookTrimWhitespaceReadModel(before)).toMatchObject({enabled: false, command: null, errorCode: "sourceTooLarge"});
    expect(() => session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [negative]})).toThrow();
    for (const range of [large, negative]) expect(await session.execute({kind: "session.trimWhitespace", sheetId, ranges: [range], expectedRevision: before.workbook.revision})).toMatchObject({status: "rejected", code: "invalidTrimWhitespace"});
    stop(); expect(notify).not.toHaveBeenCalled(); expect(session.snapshot()).toBe(before);
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("  keep  ");
  } finally {session.dispose();}
});
it("enables exactly 100000 unique selected cells and trims the original boundary cell with one history entry", async () => {
  const session = createWorkbookSession({rows: 1000, cols: 100}, () => {});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 999, col: 99, input: "  boundary   value  "}]});
    const range = {start: {row: 0, col: 0}, end: {row: 999, col: 99}};
    session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [range, range]}); await session.clearHistory();
    const before = session.snapshot(), model = getWorkbookTrimWhitespaceReadModel(before), notify = vi.fn(), stop = session.subscribe(notify);
    expect(model).toMatchObject({enabled: true, selectedCellCount: 100000, errorCode: null});
    expect((await session.execute(model.command!)).status).toBe("committed"); stop();
    expect(notify).toHaveBeenCalledOnce();
    const after = session.snapshot(); expect(after.history.undoDepth).toBe(1);
    expect(after.workbook.cell(sheetId, {row: 999, col: 99})).toMatchObject({input: "boundary value", value: "boundary value", source: {kind: "text"}});
    expect(after.workbook.document().sheets[sheetId].cells).toHaveLength(1);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(after.workbook.document())), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {expect(loaded.session.snapshot().workbook.document()).toEqual(after.workbook.document()); loaded.session.dispose();}
  } finally {session.dispose();}
});
it("disables the original generated Pivot selection and rejects a direct trim before changing its source", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["  North  ", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    const fields = ["trim-source:field:1", "trim-source:field:2"];
    expect((await session.execute({kind: "pivot.create", sheetId, name: "Trim protection", anchor: {row: 5, col: 0},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: fields},
      definition: {rowFieldIds: [fields[0]], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: fields[1], caption: "Sum of Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
    const report = session.snapshot().workbook.pivotReports()[0]; expect(report.range).toBeDefined();
    const ranges = [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}, report.range!];
    session.select(sheetId, {activeCell: {row: 1, col: 0}, ranges}); await session.clearHistory();
    const before = session.snapshot(), notify = vi.fn(), stop = session.subscribe(notify);
    expect(getWorkbookTrimWhitespaceReadModel(before)).toMatchObject({enabled: false, errorCode: "structuredRange", command: null});
    expect(await session.execute({kind: "session.trimWhitespace", sheetId, ranges, expectedRevision: before.workbook.revision})).toMatchObject({status: "rejected", code: "invalidTrimWhitespace"});
    stop(); expect(notify).not.toHaveBeenCalled(); expect(session.snapshot()).toBe(before);
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 0})?.input).toBe("  North  ");
    expect(session.snapshot().workbook.pivotReports()[0]).toEqual(report);
  } finally {session.dispose();}
});
it("refreshes the original on-source-change Pivot atomically when its padded source label is trimmed", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["  North  ", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    const fields = ["trim-refresh-source:field:1", "trim-refresh-source:field:2"];
    expect((await session.execute({kind: "pivot.create", sheetId, name: "Trim refresh", anchor: {row: 5, col: 0},
      source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: fields},
      definition: {rowFieldIds: [fields[0]], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: fields[1], caption: "Sum of Sales", summarizeBy: "sum"}]}})).status).toBe("committed");
    const report = session.snapshot().workbook.pivotReports()[0], source = session.snapshot().workbook.document().pivotSources[report.sourceId];
    expect((await session.execute({kind: "pivot.setSources", updates: [{sourceId: report.sourceId, source: {...source, refreshPolicy: "onSourceChange"}}]})).status).toBe("committed");
    session.select(sheetId, {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}]}); await session.clearHistory();
    const before = session.snapshot(), beforeDoc = before.workbook.document(), notify = vi.fn(), stop = session.subscribe(notify);
    expect(beforeDoc.pivotSources[report.sourceId]).toMatchObject({refreshPolicy: "onSourceChange", revision: 1});
    // Explicit source edits refresh consumers, including a policy-only edit.
    expect(beforeDoc.results.pivots[report.id]).toMatchObject({sourceRevision: 1, resultRevision: 2});
    expect(beforeDoc.results.pivots[report.id].layout?.cells.some(cell => cell.value === "  North  ")).toBe(true);
    expect((await session.execute(getWorkbookTrimWhitespaceReadModel(before).command!)).status).toBe("committed"); stop();
    expect(notify).toHaveBeenCalledOnce();
    const after = session.snapshot(), doc = after.workbook.document();
    expect(after.workbook.revision).toBe(before.workbook.revision + 1); expect(after.history.undoDepth).toBe(1);
    expect(doc.pivotSources[report.sourceId].revision).toBe(2);
    expect(doc.results.pivots[report.id]).toMatchObject({sourceRevision: 2, resultRevision: 3});
    expect(doc.results.pivots[report.id].layout?.cells.some(cell => cell.value === "North")).toBe(true);
    expect(doc.results.pivots[report.id].layout?.cells.some(cell => cell.value === "  North  ")).toBe(false);
    expect(after.workbook.cell(sheetId, {row: 1, col: 0})?.input).toBe("North");
    expect(notify.mock.calls[0][0].workbook.document()).toEqual(doc);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(beforeDoc);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(doc);
    const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(doc)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {expect(loaded.session.snapshot().workbook.document()).toEqual(doc); loaded.session.dispose();}
  } finally {session.dispose();}
});
