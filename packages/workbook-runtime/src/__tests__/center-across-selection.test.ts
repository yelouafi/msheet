import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

const sheetId = "sheet-1";
const definition = {ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 1}}],
  condition: {type: "blank", operator: "blank"} as const, format: {align: "centerAcrossSelection"} as const};

it("rejects centre-across conditional formats on document load", () => {
  const seed = createWorkbookRuntime({rows: 3, cols: 3}, error => {throw error;});
  const source = seed.snapshot().document(); seed.dispose();
  const loaded = loadWorkbookRuntime({...source, sheets: {...source.sheets, [sheetId]: {...source.sheets[sheetId],
    conditionalFormats: [{...definition, id: "rule-1", priority: 0}]}}}, {}, error => {throw error;});
  expect(loaded.status).toBe("rejected");
});

it("rejects centre-across CF create and update without changing published state", async () => {
  const runtime = createWorkbookRuntime({rows: 3, cols: 3}, error => {throw error;});
  try {
    const before = runtime.snapshot();
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition})).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().sheet(sheetId).conditionalFormats).toEqual([]);
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {...definition, format: {align: "center"}}})).status).toBe("committed");
    const created = runtime.snapshot();
    expect(created.sheet(sheetId).conditionalFormats).toHaveLength(1);
    expect((await runtime.execute({kind: "conditionalFormat.update", sheetId, ruleId: "rule-1", definition})).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(created);
    expect(runtime.snapshot().sheet(sheetId).conditionalFormats![0].format).toEqual({align: "center"});
  } finally {runtime.dispose();}
});

it.each([false, true])("creates an empty-format CF rule (stopIfTrue=%s)", async stopIfTrue => {
  const runtime = createWorkbookRuntime({rows: 3, cols: 3}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId,
      definition: {...definition, format: {}, stopIfTrue}})).status).toBe("committed");
    const rules = runtime.snapshot().sheet(sheetId).conditionalFormats;
    expect(rules).toHaveLength(1);
    expect(rules![0]).toEqual({id: "rule-1", priority: 0, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 1}}],
      formulaAnchor: {row: 0, col: 0}, condition: {type: "blank", operator: "blank"},
      format: {}, ...(stopIfTrue ? {stopIfTrue: true} : {})});
  } finally {runtime.dispose();}
});

it("updates, undoes and duplicates a loaded empty-format stop rule without losing stop semantics", async () => {
  const seed = createWorkbookRuntime({rows: 3, cols: 3}, error => {throw error;});
  const source = seed.snapshot().document(); seed.dispose();
  const loaded = loadWorkbookRuntime({...source, sheets: {...source.sheets, [sheetId]: {...source.sheets[sheetId], conditionalFormats: [
    {...definition, id: "stop", priority: 0, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], stopIfTrue: true, format: {}},
    {...definition, id: "bold", priority: 1, format: {bold: true}},
  ]}}}, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
  const runtime = loaded.runtime;
  try {
    const before = runtime.snapshot();
    expect(before.sheet(sheetId).conditionalFormats).toHaveLength(2);
    expect(before.format(sheetId, {row: 0, col: 0}).format?.bold).toBeUndefined();
    expect(before.format(sheetId, {row: 0, col: 1}).format?.bold).toBe(true);
    const result = await runtime.execute({kind: "conditionalFormat.update", sheetId, ruleId: "stop",
      definition: {...definition, ranges: [{start: {row: 0, col: 1}, end: {row: 0, col: 1}}], format: {}, stopIfTrue: true}});
    expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error("Expected range update");
    const updated = runtime.snapshot();
    expect(updated.sheet(sheetId).conditionalFormats).toHaveLength(2);
    expect(updated.sheet(sheetId).conditionalFormats!.map(rule => [rule.id, rule.priority, rule.stopIfTrue, rule.format, rule.ranges]))
      .toEqual([["stop", 0, true, {}, [{start: {row: 0, col: 1}, end: {row: 0, col: 1}}]],
        ["bold", 1, undefined, {bold: true}, [{start: {row: 0, col: 0}, end: {row: 0, col: 1}}]]]);
    expect(updated.format(sheetId, {row: 0, col: 0}).format?.bold).toBe(true);
    expect(updated.format(sheetId, {row: 0, col: 1}).format?.bold).toBeUndefined();
    await runtime.restore(result.commit.history, "undo");
    const undone = runtime.snapshot();
    expect(undone.document()).toEqual(before.document());
    expect(undone.sheet(sheetId).conditionalFormats).toHaveLength(2);
    expect(undone.sheet(sheetId).conditionalFormats![0].ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]);
    expect(undone.format(sheetId, {row: 0, col: 0}).format?.bold).toBeUndefined();
    expect(undone.format(sheetId, {row: 0, col: 1}).format?.bold).toBe(true);
    expect((await runtime.execute({kind: "conditionalFormat.duplicate", sheetId, ruleId: "stop"})).status).toBe("committed");
    const duplicated = runtime.snapshot();
    expect(duplicated.sheet(sheetId).conditionalFormats).toHaveLength(3);
    expect(duplicated.sheet(sheetId).conditionalFormats!.map(rule => [rule.id, rule.priority, rule.stopIfTrue, rule.format, rule.ranges]))
      .toEqual([["stop", 0, true, {}, [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]],
        ["rule-1", 1, true, {}, [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]],
        ["bold", 2, undefined, {bold: true}, [{start: {row: 0, col: 0}, end: {row: 0, col: 1}}]]]);
    expect(duplicated.format(sheetId, {row: 0, col: 0}).format?.bold).toBeUndefined();
    expect(duplicated.format(sheetId, {row: 0, col: 1}).format?.bold).toBe(true);
  } finally {runtime.dispose();}
});

it("keeps a native empty-format stop rule and its evaluation through document reload", () => {
  const seed = createWorkbookRuntime({rows: 3, cols: 3}, error => {throw error;});
  const source = seed.snapshot().document(); seed.dispose();
  let document: typeof source = {...source, sheets: {...source.sheets, [sheetId]: {...source.sheets[sheetId], conditionalFormats: [
    {...definition, id: "stop", priority: 0, stopIfTrue: true, format: {}},
    {...definition, id: "bold", priority: 1, format: {bold: true}},
  ]}}};
  for (const stage of ["load", "reload"] as const) {
    const loaded = loadWorkbookRuntime(document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const snapshot = loaded.runtime.snapshot();
      expect(snapshot.sheet(sheetId).conditionalFormats).toHaveLength(2);
      expect(snapshot.sheet(sheetId).conditionalFormats!.map(rule => [rule.id, rule.priority, rule.stopIfTrue, rule.format]))
        .toEqual([["stop", 0, true, {}], ["bold", 1, undefined, {bold: true}]]);
      expect(snapshot.format(sheetId, {row: 0, col: 0}).format?.bold).toBeUndefined();
      if (stage === "load") document = snapshot.document();
    } finally {loaded.runtime.dispose();}
  }
});
