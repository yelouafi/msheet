import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1";
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 60, cols: 16}, () => {});
  try {
    for (const row of [0, 2]) {
      expect((await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
        ranges: [{start: {row, col: 0}, end: {row, col: 0}}],
        condition: {type: "cellValue", operator: "greaterThan", value: 0}, format: {bold: true},
      }})).status).toBe("committed");
      expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {
        ranges: [{start: {row, col: 1}, end: {row, col: 1}}],
        condition: {kind: "list", source: {kind: "literal", values: ["yes", "no"]}}, allowBlank: true, invalidBehavior: "reject",
      }})).status).toBe("committed");
    }
    return JSON.parse(JSON.stringify(runtime.snapshot().document()));
  } finally {runtime.dispose();}
}
it("rejects noncanonical border keys and perimeter owners outside the grid", async () => {
  const contribution = {style: {color: "#111827", width: 1, lineStyle: "solid"}, order: 1};
  for (const edges of [{"h:01:0": {end: contribution}}, {"h:0:0": {start: contribution}}]) {
    const document = await fixture(); document.sheets[sheetId].borderEdges = edges;
    expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  }
});
it("rejects both out-of-worksheet rule targets at construction", async () => {
  for (const field of ["conditionalFormats", "dataValidationRules"]) {
    const document = await fixture(); document.sheets[sheetId][field][0].ranges[0].end.row = 1048576;
    expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  }
});
it("rejects blank and missing conditional-format IDs before normalization", async () => {
  for (const id of ["", undefined]) {
    const document = await fixture(), rule = document.sheets[sheetId].conditionalFormats[0];
    if (id === undefined) delete rule.id; else rule.id = id;
    expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  }
});
it("rejects blank and missing data-validation IDs before normalization", async () => {
  for (const id of ["", undefined]) {
    const document = await fixture(), rule = document.sheets[sheetId].dataValidationRules[0];
    if (id === undefined) delete rule.id; else rule.id = id;
    expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  }
});
it("rejects duplicate IDs in both rule collections", async () => {
  for (const field of ["conditionalFormats", "dataValidationRules"]) {
    const document = await fixture(), rules = document.sheets[sheetId][field]; rules[1].id = rules[0].id;
    expect(loadWorkbookRuntime(document, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  }
});
it("retains valid rule identities and continues allocation above both restored collections", async () => {
  const document = await fixture(), loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  try {
    expect(loaded.runtime.snapshot().document()).toEqual(document);
    expect((await loaded.runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 4, col: 0}, end: {row: 4, col: 0}}],
      condition: {type: "cellValue", operator: "greaterThan", value: 0}, format: {bold: true},
    }})).status).toBe("committed");
    expect(loaded.runtime.snapshot().sheet(sheetId).conditionalFormats?.map(rule => rule.id)).toEqual(["rule-1", "rule-3", "rule-5"]);
    expect(loaded.runtime.snapshot().sheet(sheetId).dataValidationRules?.map(rule => rule.id)).toEqual(["rule-2", "rule-4"]);
  } finally {loaded.runtime.dispose();}
});
