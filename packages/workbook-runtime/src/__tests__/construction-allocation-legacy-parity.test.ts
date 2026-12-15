import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", penultimate = Number.MAX_SAFE_INTEGER - 2, last = Number.MAX_SAFE_INTEGER - 1;
const range = (row: number) => ({start: {row, col: 0}, end: {row, col: 0}});
const cf = (row: number, format: {bold?: boolean; italic?: boolean} = {bold: true}): WorkbookCommand => ({kind: "conditionalFormat.create", sheetId,
  definition: {ranges: [range(row)], condition: {type: "cellValue", operator: "greaterThan", value: 0}, format}});
const dv = (row: number, values = ["yes"]): WorkbookCommand => ({kind: "dataValidation.create", sheetId,
  definition: {ranges: [range(row)], condition: {kind: "list", source: {kind: "literal", values}}, allowBlank: true, invalidBehavior: "reject"}});
async function fixture(kind: "conditionalFormats" | "dataValidationRules", suffix = penultimate) {
  const source = createWorkbookRuntime({rows: 8, cols: 4}, () => {});
  try {
    expect((await source.execute(kind === "conditionalFormats" ? cf(0) : dv(0))).status).toBe("committed");
    const document = JSON.parse(JSON.stringify(source.snapshot().document()));
    document.sheets[sheetId][kind][0].id = `rule-${suffix}`;
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    return loaded.runtime;
  } finally {source.dispose();}
}
it("keeps the final conditional-format ID available for an empty style after rejecting an invalid formula", async () => {
  const runtime = await fixture("conditionalFormats"), before = runtime.snapshot().document();
  try {
    expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [range(1)], condition: {type: "formula", formula: "="}, format: {},
    }})).status).toBe("rejected");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.execute(cf(2, {}))).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).conditionalFormats?.map(rule => rule.id)).toEqual([`rule-${penultimate}`, `rule-${last}`]);
    expect(runtime.snapshot().sheet(sheetId).conditionalFormats![1].format).toEqual({});
    const after = runtime.snapshot().document();
    expect((await runtime.execute(cf(3))).status).toBe("rejected");
    expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
it("keeps the final validation ID available after rejecting an empty list", async () => {
  const runtime = await fixture("dataValidationRules"), before = runtime.snapshot().document();
  try {
    expect((await runtime.execute(dv(1, []))).status).toBe("rejected");
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.execute(dv(2, ["no"]))).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules?.map(rule => rule.id)).toEqual([`rule-${penultimate}`, `rule-${last}`]);
    const after = runtime.snapshot().document();
    expect((await runtime.execute(dv(3))).status).toBe("rejected");
    expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
it("rolls back an exhausted range-fill batch without publishing or consuming its first reservation", async () => {
  const runtime = await fixture("conditionalFormats"), before = runtime.snapshot().document(), observe = vi.fn();
  const unsubscribe = runtime.subscribe(observe);
  try {
    const result = await runtime.execute({kind: "workbook.batch", commands: [1, 2].map(row => ({kind: "range.fill", sheetId,
      range: {start: {row: 0, col: 0}, end: {row, col: 0}}, options: {kind: "copy", direction: "down"}}))});
    expect(result.status).toBe("rejected"); expect(observe).not.toHaveBeenCalled();
    expect(runtime.snapshot().document()).toEqual(before);
    expect((await runtime.execute(cf(3, {italic: true}))).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).conditionalFormats?.map(rule => rule.id)).toEqual([`rule-${penultimate}`, `rule-${last}`]);
  } finally {unsubscribe(); runtime.dispose();}
});
it("continues allocation above an imported generated conditional-format identity", async () => {
  const runtime = await fixture("conditionalFormats", 8);
  try {
    expect((await runtime.execute(cf(1))).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).conditionalFormats?.map(rule => rule.id)).toEqual(["rule-8", "rule-9"]);
  } finally {runtime.dispose();}
});
it("rejects empty literal-list updates and applies while preserving imported empty definitions", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 4}, () => {});
  try {
    const command = dv(0);
    if (command.kind !== "dataValidation.create") throw new Error("Expected validation definition");
    expect((await runtime.execute(command)).status).toBe("committed");
    const before = runtime.snapshot().document(), definition = {...command.definition,
      condition: {kind: "list" as const, source: {kind: "literal" as const, values: []}}};
    for (const edit of [{kind: "dataValidation.update", sheetId, ruleId: "rule-1", definition},
      {kind: "dataValidation.apply", sheetId, definition}] as const) {
      expect(await runtime.execute(edit)).toMatchObject({status: "rejected", code: "invalidDataValidation"});
      expect(runtime.snapshot().document()).toEqual(before);
    }
    const document = JSON.parse(JSON.stringify(before));
    document.sheets[sheetId].dataValidationRules[0].condition.source.values = [];
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status === "loaded") {
      expect(loaded.runtime.snapshot().document()).toEqual(document);
      loaded.runtime.dispose();
    }
  } finally {runtime.dispose();}
});
