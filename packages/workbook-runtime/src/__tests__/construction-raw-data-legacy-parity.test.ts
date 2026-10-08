import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1";
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 60, cols: 16}, () => {});
  try {
    for (const row of [0, 2]) {
      expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
        ranges: [{start: {row, col: 0}, end: {row, col: 0}}], condition: {type: "cellValue", operator: "greaterThan", value: 0}, format: {bold: true}}})).status).toBe("committed");
      expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
        ranges: [{start: {row, col: 1}, end: {row, col: 1}}], condition: {kind: "list", source: {kind: "literal", values: ["yes", "no"]}},
        allowBlank: true, invalidBehavior: "reject"}})).status).toBe("committed");
    }
    return JSON.parse(JSON.stringify(runtime.snapshot().document()));
  } finally {runtime.dispose();}
}
it("rejects raw rule defects without filtering coercing or dropping their invalid data", async () => {
  for (const defect of ["CF condition", "stop flag", "DV condition", "NaN range", "literal values"]) {
    const document = await fixture(), sheet = document.sheets[sheetId];
    if (defect === "CF condition") sheet.conditionalFormats[0].condition = {type: "unsupported"};
    if (defect === "stop flag") sheet.conditionalFormats[0].stopIfTrue = "yes";
    if (defect === "DV condition") sheet.dataValidationRules[0].condition = {kind: "unknown"};
    if (defect === "NaN range") sheet.dataValidationRules[0].ranges.push({start: {row: NaN, col: 0}, end: {row: 1, col: 0}});
    if (defect === "literal values") Object.assign(sheet.dataValidationRules[0].condition, {
      source: {kind: "literal", values: ["yes", 42, "", "YES"]}, values: ["yes", 42, "", "YES"]});
    expect(loadWorkbookRuntime(document, {}, () => {}), defect).toMatchObject({status: "rejected", code: "invalidDocument"});
  }
});
it("preserves explicit priority 42 through loading rather than rewriting it to array order", async () => {
  const document = await fixture(); document.sheets[sheetId].conditionalFormats[0].priority = 42;
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") {
    expect(loaded.runtime.snapshot().document()).toEqual(document);
    expect(loaded.runtime.snapshot().sheet(sheetId).conditionalFormats?.[0].priority).toBe(42);
    loaded.runtime.dispose();
  }
});
it("rejects a NaN border contribution order without replacing it with zero", async () => {
  const document = await fixture(); document.sheets[sheetId].borderEdges["h:1:0"] = {
    end: {style: {color: "#111827", width: 1, lineStyle: "solid"}, order: NaN}};
  expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
});
it("rejects invalid perimeter styles in both raw legacy and explicit owner representations", async () => {
  for (const style of [{color: "#111827", width: 0, lineStyle: "solid"}, {color: "#111827", width: 1, lineStyle: "ridge"}]) {
    for (const edge of [style, {end: {style, order: 0}}]) {
      const document = await fixture(); document.sheets[sheetId].borderEdges["h:0:0"] = edge;
      expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
    }
  }
  const document = await fixture(); document.sheets[sheetId].borderEdges["h:0:0"] = {
    end: {style: {color: "#111827", width: 1, lineStyle: "solid"}, order: 0}};
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(document); loaded.runtime.dispose();}
});
