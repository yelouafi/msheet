import {expect, it} from "vitest";
import {importWorkbookRuntime} from "@msheet/workbook-runtime";
import {createWorkbookSession, loadWorkbookSession, type WorkbookSessionCommand} from "../../workbook-session";
import {getWorkbookConditionalFormatReadModel} from "../../workbook-conditional-format";

async function verify(scenario: "priority" | "ties" | "foreign") {
  const seed = createWorkbookSession({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1", host = scenario === "foreign" ? "sheet-2" : sheetId;
  const commit = async (command: WorkbookSessionCommand) => {expect((await seed.execute(command)).status).toBe("committed");};
  let document;
  try {
    for (const [row, name] of [[1, "T"], [4, "U"]] as const) {
      await commit({kind: "cells.write", sheetId, writes: ["First", "Removed", "Last"].map((input, index) => ({row, col: index + 1, input}))});
      await commit({kind: "table.create", sheetId, name, start: {row, col: 1}, end: {row: row + 1, col: 3}});
    }
    if (scenario === "foreign") await commit({kind: "sheet.create", name: "Sheet2"});
    document = JSON.parse(JSON.stringify(seed.snapshot().workbook.document()));
  } finally {seed.dispose();}
  const rule = (id: string, col: number, priority: number, formula: string, format: object) => ({id,
    ranges: [{start: {row: 0, col}, end: {row: 0, col}}], priority, condition: {type: "formula", formula}, format});
  const rules = scenario === "priority" ? [rule("priority-one", 0, 1, "=1", {bold: true}), rule("priority-zero", 1, 0, "=T[Removed]>0", {italic: true})]
    : [rule("first", 0, scenario === "foreign" ? 1 : 0, "=1", {bold: true}),
      rule("affected", 2, 0, "=T[Removed]>0", scenario === "foreign" ? {underline: true} : {italic: true}),
      rule("last", 3, 0, "=2", scenario === "foreign" ? {strikethrough: true} : {underline: true})];
  document.sheets[host].conditionalFormats = rules;
  if (scenario !== "priority") {
    for (const issue of ["blank", "negative", "duplicates", "combined"]) {
      const malformed = JSON.parse(JSON.stringify(document));
      const bad = malformed.sheets[host].conditionalFormats;
      if (issue === "duplicates" || issue === "combined") bad.forEach((rule: {id: string}) => {rule.id = "duplicate-rule-id";});
      if (issue === "blank" || issue === "negative" || issue === "combined")
        bad.splice(1, 0, rule(issue === "negative" ? "invalid-priority" : " ", 1,
          issue === "blank" ? 0 : -1, scenario === "foreign" ? "=3" : "=1", scenario === "foreign" ? {italic: true} : {bold: true}));
      expect(loadWorkbookSession(malformed, {}, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
      const {results, ...authored} = malformed;
      expect(importWorkbookRuntime({authored, retainedPivots: results.pivots, evaluation: results.evaluation}, {}, () => {}))
        .toMatchObject({status: "rejected", code: "invalidDocument"});
    }
  }
  const loaded = loadWorkbookSession(document, {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  const session = loaded.session;
  try {
    session.activateSheet(host);
    const before = session.snapshot(), original = before.workbook.document();
    const expectedIds = scenario === "priority" ? ["priority-zero", "priority-one"] : scenario === "foreign" ? ["affected", "last", "first"] : ["first", "affected", "last"];
    expect(getWorkbookConditionalFormatReadModel(before).rules.map(entry => entry.rule.id)).toEqual(expectedIds);
    expect((await session.execute({kind: "range.shiftCells", sheetId, axis: "column", operation: "delete",
      range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}})).status).toBe("committed");
    const after = session.snapshot(), deleted = after.workbook.document(), model = getWorkbookConditionalFormatReadModel(after);
    expect(model.rules.map(entry => entry.rule.id)).toEqual(expectedIds);
    expect(model.rules.map(entry => entry.rule.condition.type === "formula" ? entry.rule.condition.formula : "unexpected"))
      .toEqual(scenario === "priority" ? ["=#REF!>0", "=1"] : scenario === "foreign" ? ["=#REF!>0", "=2", "=1"] : ["=1", "=#REF!>0", "=2"]);
    // Storage keeps authored priorities; the semantic read model owns ordering.
    expect(after.workbook.sheet(host).conditionalFormats!.map(rule => [rule.id, rule.priority])).toEqual(rules.map(rule => [rule.id, rule.priority]));
    expect(after.workbook.format(host, {row: 0, col: 0}).format?.bold).toBe(true);
    const affectedCol = scenario === "priority" ? 1 : 2;
    expect(after.workbook.format(host, {row: 0, col: affectedCol}).format?.[scenario === "foreign" ? "underline" : "italic"]).not.toBe(true);
    if (scenario !== "priority") expect(after.workbook.format(host, {row: 0, col: 3}).format?.[scenario === "foreign" ? "strikethrough" : "underline"]).toBe(true);
    expect((await session.undo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(original);
    expect((await session.redo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(deleted);
    const reopened = loadWorkbookSession(JSON.parse(JSON.stringify(deleted)), {}, () => {});
    expect(reopened.status).toBe("loaded"); if (reopened.status !== "loaded") throw Error(JSON.stringify(reopened));
    try {
      reopened.session.activateSheet(host);
      expect(reopened.session.snapshot().workbook.document()).toEqual(deleted);
      expect(getWorkbookConditionalFormatReadModel(reopened.session.snapshot()).rules.map(entry => entry.rule)).toEqual(model.rules.map(entry => entry.rule));
    } finally {reopened.session.dispose();}
    expect(before.workbook.document()).toEqual(original); expect(after.workbook.document()).toEqual(deleted);
  } finally {session.dispose();}
}

it("rewrites the priority-sorted conditional-format owner without changing authored storage order", async () => {await verify("priority");});
it("rejects malformed tied conditional-format identities and preserves valid stable tie ordering", async () => {await verify("ties");});
it("rewrites priority-sorted conditional-format owners on a non-target sheet", async () => {await verify("foreign");});
