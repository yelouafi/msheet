import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must not load legacy workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession, loadWorkbookSession, createWorkbookConditionalFormatCommand, type WorkbookSession} from "../runtime";
const sessions: WorkbookSession[] = [];
afterEach(() => {for (const session of sessions.splice(0)) session.dispose();});
function createFixture() {const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;}); sessions.push(session); return {session};}
function activeSheetId(session: WorkbookSession) {return session.snapshot().activeSheetId;}
function effectiveFormat(session: WorkbookSession, row: number, col: number) {return session.snapshot().workbook.format(activeSheetId(session), {row, col}).format;}


  it("rewrites custom conditional formulas during structural row inserts", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 1, input: "Done"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 2, col: 1, input: "Todo"}]});
    session.select(activeSheetId(session), {activeCell: { row: 1, col: 0 }, ranges: [{start: { row: 1, col: 0 }, end: { row: 2, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "formula", formula: '=$B2="Done"' }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(true);

    expect(effectiveFormat(session, 1, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(session, 2, 0)?.bgColor).toBeUndefined();

    expect((await session.execute({kind: "sheet.spliceAxis", sheetId: sheetId, axis: "row", operation: "insert", index: 0, count: 1})).status === "committed").toBe(true);

    const rule = session.snapshot().workbook.sheet(sheetId).conditionalFormats?.[0];
    expect(rule?.ranges).toEqual([
      { start: { row: 2, col: 0 }, end: { row: 3, col: 0 } },
    ]);
    expect(rule?.condition).toEqual({
      type: "formula",
      formula: '=$B3="Done"',
    });
    expect(effectiveFormat(session, 2, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(session, 3, 0)?.bgColor).toBeUndefined();
  });


  it("rewrites formula operands in conditional format rules during structural row inserts", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "2"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "2"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 1, input: "1"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 1, input: "3"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 1, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=B1-1" },
      }, format: { textColor: "#123456" }}))).status === "committed").toBe(true);

    expect(effectiveFormat(session, 0, 0)?.textColor).toBe("#123456");
    expect(effectiveFormat(session, 1, 0)?.textColor).toBeUndefined();

    expect((await session.execute({kind: "sheet.spliceAxis", sheetId: sheetId, axis: "row", operation: "insert", index: 0, count: 1})).status === "committed").toBe(true);

    const rule = session.snapshot().workbook.sheet(sheetId).conditionalFormats?.[0];
    expect(rule?.ranges).toEqual([
      { start: { row: 1, col: 0 }, end: { row: 2, col: 0 } },
    ]);
    expect(rule?.condition).toEqual({
      type: "cellValue",
      operator: "greaterThan",
      value: { kind: "formula", formula: "=B2-1" },
    });
    expect(effectiveFormat(session, 1, 0)?.textColor).toBe("#123456");
    expect(effectiveFormat(session, 2, 0)?.textColor).toBeUndefined();
  });


  it("rewrites visual-rule formulas during structural column inserts", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 1, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "colorScale",
        minColor: "#f8696b",
        min: { type: "formula", value: { kind: "formula", formula: "=A1" } },
        maxColor: "#63be7b",
        max: { type: "formula", value: { kind: "formula", formula: "=B1" } },
      }, format: {}}))).status === "committed").toBe(true);
    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "iconSet",
        iconSet: "3Arrows",
        thresholds: [
          { type: "formula", value: { kind: "formula", formula: "=A1" } },
          { type: "percent", value: { kind: "formula", formula: "=B1" }, inclusive: false },
        ],
      }, format: {}}))).status === "committed").toBe(true);
    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "dataBar",
        color: "#4f86f7",
        min: { type: "formula", value: { kind: "formula", formula: "=A1-1" } },
        max: { type: "formula", value: { kind: "formula", formula: "=B1+1" } },
      }, format: {}}))).status === "committed").toBe(true);

    expect((await session.execute({kind: "sheet.spliceAxis", sheetId: sheetId, axis: "column", operation: "insert", index: 0, count: 1})).status === "committed").toBe(true);

    const rules = session.snapshot().workbook.sheet(sheetId).conditionalFormats ?? [];
    const colorScaleRule = rules.find((rule) => rule.condition.type === "colorScale");
    const dataBarRule = rules.find((rule) => rule.condition.type === "dataBar");
    const iconSetRule = rules.find((rule) => rule.condition.type === "iconSet");

    expect(colorScaleRule?.ranges).toEqual([
      { start: { row: 0, col: 1 }, end: { row: 1, col: 1 } },
    ]);
    expect(colorScaleRule?.condition).toEqual({
      type: "colorScale",
      minColor: "#f8696b",
      min: { type: "formula", value: { kind: "formula", formula: "=B1" } },
      maxColor: "#63be7b",
      max: { type: "formula", value: { kind: "formula", formula: "=C1" } },
    });
    expect(dataBarRule?.ranges).toEqual([
      { start: { row: 0, col: 1 }, end: { row: 1, col: 1 } },
    ]);
    expect(dataBarRule?.condition).toEqual({
      type: "dataBar",
      color: "#4f86f7",
      min: { type: "formula", value: { kind: "formula", formula: "=B1-1" } },
      max: { type: "formula", value: { kind: "formula", formula: "=C1+1" } },
    });
    expect(iconSetRule?.ranges).toEqual([
      { start: { row: 0, col: 1 }, end: { row: 1, col: 1 } },
    ]);
    expect(iconSetRule?.condition).toEqual({
      type: "iconSet",
      iconSet: "3Arrows",
      thresholds: [
        { type: "formula", value: { kind: "formula", formula: "=B1" } },
        { type: "percent", value: { kind: "formula", formula: "=C1" }, inclusive: false },
      ],
    });
  });


  it("rewrites cross-sheet conditional formulas and preserves rules when refs become #REF!", async () => {
    const {session} = createFixture();
    const sheet1Id = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheet1Id, writes: [{row: 0, col: 0, input: "1"}]});
    expect((await session.createSheet("Sheet2")).status).toBe("committed");
    const sheet2Id = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheet2Id, writes: [{row: 0, col: 0, input: "x"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 0, col: 0 }}]});
    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "formula", formula: "=Sheet1!A1>0" }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(true);

    expect(effectiveFormat(session, 0, 0)?.bgColor).toBe("#fce8e6");
    expect((await session.execute({kind: "sheet.spliceAxis", sheetId: sheet1Id, axis: "row", operation: "delete", index: 0, count: 1})).status === "committed").toBe(true);

    const rule = session.snapshot().workbook.sheet(sheet2Id).conditionalFormats?.[0];
    expect(rule?.condition).toEqual({
      type: "formula",
      formula: "=#REF!>0",
    });
    expect(session.snapshot().workbook.sheet(sheet2Id).conditionalFormats).toHaveLength(1);
    expect(effectiveFormat(session, 0, 0)?.bgColor).toBeUndefined();
  });
it("restores conditional-format rules and effective formatting from serialized current documents", async () => {
  const {session} = createFixture();
  await session.pasteText("7"); session.goTo("A1");
  expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {bgColor: "#fce8e6"}}))).status).toBe("committed");
  const saved = JSON.parse(JSON.stringify(session.snapshot().workbook.document()));
  expect(saved.sheets["sheet-1"].conditionalFormats).toHaveLength(1);
  const loaded = loadWorkbookSession(saved, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error("Expected reload");
  sessions.push(loaded.session);
  expect(loaded.session.snapshot().workbook.document()).toEqual(saved);
  expect(effectiveFormat(loaded.session, 0, 0)?.bgColor).toBe("#fce8e6");
});
