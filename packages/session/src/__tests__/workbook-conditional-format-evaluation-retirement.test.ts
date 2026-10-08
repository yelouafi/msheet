import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must not load legacy workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {buildDateSerial} from "@msheet/core/temporal";
import type {ConditionalFormatCondition} from "@msheet/core/types";
import {createWorkbookSession, createWorkbookConditionalFormatCommand, type WorkbookSession} from "../runtime";
const sessions: WorkbookSession[] = [];
afterEach(() => {for (const session of sessions.splice(0)) session.dispose();});
function createFixture() {const session = createWorkbookSession({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, error => {throw error;}); sessions.push(session); return {session};}
function activeSheetId(session: WorkbookSession) {return session.snapshot().activeSheetId;}
function effectiveFormat(session: WorkbookSession, row: number, col: number) {return session.snapshot().workbook.format(activeSheetId(session), {row, col}).format;}


  it("applies text style fields from conditional format rules", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "8"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "4"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 1, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: {
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
      fontFamily: "Georgia, serif",
      fontSize: 18,
    }}))).status === "committed").toBe(true);

    expect(effectiveFormat(session, 0, 0)).toMatchObject({
      bold: true,
      italic: true,
      underline: true,
      strikethrough: true,
      fontFamily: "Georgia, serif",
      fontSize: 18,
    });
    expect(effectiveFormat(session, 1, 0)?.bold).toBeUndefined();
  });


  it("keeps conditional formatting history-aware", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "9"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 0, col: 0 }}]});
    (await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {type: "cellValue", operator: "greaterThan", value: 5}, format: { bgColor: "#fce8e6" }}))).status === "committed";

    expect(effectiveFormat(session, 0, 0)?.bgColor).toBe("#fce8e6");
    await session.undo();
    expect(session.snapshot().workbook.sheet(sheetId).conditionalFormats ?? []).toEqual([]);
    expect(effectiveFormat(session, 0, 0)?.bgColor).toBeUndefined();
    await session.redo();
    expect(effectiveFormat(session, 0, 0)?.bgColor).toBe("#fce8e6");
  });


  it("evaluates cell-value comparison operators", async () => {
    const cases: Array<{
      condition: ConditionalFormatCondition;
      expected: boolean;
      name: string;
    }> = [
      {
        name: "greater than",
        condition: { type: "cellValue", operator: "greaterThan", value: 4 },
        expected: true,
      },
      {
        name: "greater than false",
        condition: { type: "cellValue", operator: "greaterThan", value: 5 },
        expected: false,
      },
      {
        name: "greater than or equal",
        condition: { type: "cellValue", operator: "greaterThanOrEqual", value: 5 },
        expected: true,
      },
      {
        name: "less than",
        condition: { type: "cellValue", operator: "lessThan", value: 6 },
        expected: true,
      },
      {
        name: "less than false",
        condition: { type: "cellValue", operator: "lessThan", value: 5 },
        expected: false,
      },
      {
        name: "less than or equal",
        condition: { type: "cellValue", operator: "lessThanOrEqual", value: 5 },
        expected: true,
      },
      {
        name: "equal to",
        condition: { type: "cellValue", operator: "equalTo", value: 5 },
        expected: true,
      },
      {
        name: "not equal to",
        condition: { type: "cellValue", operator: "notEqualTo", value: 4 },
        expected: true,
      },
      {
        name: "not equal to false",
        condition: { type: "cellValue", operator: "notEqualTo", value: 5 },
        expected: false,
      },
      {
        name: "between",
        condition: { type: "cellValue", operator: "between", value: 4, value2: 6 },
        expected: true,
      },
      {
        name: "between false",
        condition: { type: "cellValue", operator: "between", value: 6, value2: 8 },
        expected: false,
      },
      {
        name: "not between",
        condition: { type: "cellValue", operator: "notBetween", value: 6, value2: 8 },
        expected: true,
      },
      {
        name: "not between false",
        condition: { type: "cellValue", operator: "notBetween", value: 4, value2: 6 },
        expected: false,
      },
    ];

    for (const { condition, expected, name } of cases) {
      const {session} = createFixture();
      const sheetId = activeSheetId(session);

      await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "5"}]});
      session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 0, col: 0 }}]});
      expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: condition, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(true);
      expect(effectiveFormat(session, 0, 0)?.bgColor, name).toBe(
        expected ? "#fce8e6" : undefined,
      );
    }
  });


  it("normalizes between bounds in conditional format rules", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "7"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 0, col: 0 }}]});
    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "cellValue", operator: "between", value: 10, value2: 5 }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(true);

    expect(session.snapshot().workbook.sheet(sheetId).conditionalFormats?.[0]?.condition).toEqual({
      type: "cellValue",
      operator: "between",
      value: 5,
      value2: 10,
    });
    expect(effectiveFormat(session, 0, 0)?.bgColor).toBe("#fce8e6");
  });


  it("evaluates cell-value formula operands relative to the apply range", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "3"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "7"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 1, input: "4"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 1, input: "6"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 1, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=$B1" },
      }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(true);

    expect(session.snapshot().workbook.sheet(sheetId).conditionalFormats?.[0]?.condition).toEqual({
      type: "cellValue",
      operator: "greaterThan",
      value: { kind: "formula", formula: "=$B1" },
    });
    expect(effectiveFormat(session, 0, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(session, 1, 0)?.bgColor).toBe("#fce8e6");
  });


  it("evaluates both between operands as relative formulas", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "5"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "9"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 1, input: "4"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 1, input: "6"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 2, input: "10"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 2, input: "8"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 1, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "cellValue",
        operator: "between",
        value: { kind: "formula", formula: "=B1" },
        value2: { kind: "formula", formula: "=C1" },
      }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(true);

    expect(effectiveFormat(session, 0, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(session, 1, 0)?.bgColor).toBeUndefined();
  });


  it("scalarizes range formula operands and ignores operand errors", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "6"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "9"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 1, input: "5"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 1, input: "10"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 1, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=B1:B2" },
      }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(true);
    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=1/0" },
      }, format: { textColor: "#0b8043" }}))).status === "committed").toBe(true);

    expect(effectiveFormat(session, 0, 0)).toMatchObject({
      bgColor: "#fce8e6",
    });
    expect(effectiveFormat(session, 0, 0)?.textColor).toBeUndefined();
    expect(effectiveFormat(session, 1, 0)?.bgColor).toBeUndefined();
  });


  it("rejects malformed conditional format formulas", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "7"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 0, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "formula", formula: "=A1>" }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(false);
    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "cellValue",
        operator: "greaterThan",
        value: { kind: "formula", formula: "=B1+" },
      }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(false);
    expect(session.snapshot().workbook.sheet(sheetId).conditionalFormats ?? []).toEqual([]);
  });



  it("evaluates text formula operands", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "Project Alpha"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 1, input: "alpha"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 0, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "text",
        operator: "contains",
        value: { kind: "formula", formula: "=B1" },
      }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(true);

    expect(effectiveFormat(session, 0, 0)?.bgColor).toBe("#fce8e6");
  });


  it("evaluates text and blank conditional format rules", async () => {
    const cases: Array<{
      input?: string;
      condition: ConditionalFormatCondition;
      expected: boolean;
      name: string;
    }> = [
      {
        name: "text contains",
        input: "Project Alpha",
        condition: { type: "text", operator: "contains", value: "alpha" },
        expected: true,
      },
      {
        name: "text does not contain",
        input: "Project Alpha",
        condition: { type: "text", operator: "notContains", value: "beta" },
        expected: true,
      },
      {
        name: "text begins with",
        input: "Project Alpha",
        condition: { type: "text", operator: "beginsWith", value: "project" },
        expected: true,
      },
      {
        name: "text ends with",
        input: "Project Alpha",
        condition: { type: "text", operator: "endsWith", value: "ALPHA" },
        expected: true,
      },
      {
        name: "text is exactly",
        input: "Project Alpha",
        condition: { type: "text", operator: "equalTo", value: "project alpha" },
        expected: true,
      },
      {
        name: "text contains false",
        input: "Project Alpha",
        condition: { type: "text", operator: "contains", value: "done" },
        expected: false,
      },
      {
        name: "blank",
        condition: { type: "blank", operator: "blank" },
        expected: true,
      },
      {
        name: "non blank",
        input: "Project Alpha",
        condition: { type: "blank", operator: "nonBlank" },
        expected: true,
      },
      {
        name: "non blank false",
        condition: { type: "blank", operator: "nonBlank" },
        expected: false,
      },
      {
        name: "error",
        input: "=1/0",
        condition: { type: "error", operator: "error" },
        expected: true,
      },
      {
        name: "no error",
        input: "Project Alpha",
        condition: { type: "error", operator: "nonError" },
        expected: true,
      },
      {
        name: "no error false",
        input: "=1/0",
        condition: { type: "error", operator: "nonError" },
        expected: false,
      },
    ];

    for (const { condition, expected, input, name } of cases) {
      const {session} = createFixture();
      const sheetId = activeSheetId(session);

      if (input !== undefined) {
        await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: input}]});
      }
      session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 0, col: 0 }}]});
      expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: condition, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(true);
      expect(effectiveFormat(session, 0, 0)?.bgColor, name).toBe(
        expected ? "#fce8e6" : undefined,
      );
    }
  });


  it("evaluates duplicate and unique value conditional format rules across apply ranges", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "Alpha"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "alpha"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 2, col: 0, input: "Beta"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 3, col: 0, input: "5"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 4, col: 0, input: "5"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 5, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "duplicateValues", operator: "duplicate" }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(true);

    expect(effectiveFormat(session, 0, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(session, 1, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(session, 2, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(session, 3, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(session, 4, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(session, 5, 0)?.bgColor).toBeUndefined();

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "duplicateValues", operator: "unique" }, format: { textColor: "#0b8043" }}))).status === "committed").toBe(true);

    expect(effectiveFormat(session, 0, 0)?.textColor).toBeUndefined();
    expect(effectiveFormat(session, 2, 0)?.textColor).toBe("#0b8043");
    expect(effectiveFormat(session, 5, 0)?.textColor).toBeUndefined();
  });


  it("evaluates two-color scale conditional format rules over numeric apply ranges", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "0"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "50"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 2, col: 0, input: "100"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 3, col: 0, input: "Text"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 4, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "colorScale", minColor: "#000", maxColor: "#fff" }, format: {}}))).status === "committed").toBe(true);

    const rule = session.snapshot().workbook.sheet(sheetId).conditionalFormats?.[0];
    expect(rule?.condition).toEqual({
      type: "colorScale",
      minColor: "#000000",
      maxColor: "#ffffff",
    });
    expect(rule?.format).toEqual({ bgColor: "#000000" });
    expect(effectiveFormat(session, 0, 0)?.bgColor).toBe("#000000");
    expect(effectiveFormat(session, 1, 0)?.bgColor).toBe("#808080");
    expect(effectiveFormat(session, 2, 0)?.bgColor).toBe("#ffffff");
    expect(effectiveFormat(session, 3, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(session, 4, 0)?.bgColor).toBeUndefined();
  });


  it("uses the max color when every color-scale value is equal", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "5"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "5"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 1, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "colorScale", minColor: "#112233", maxColor: "#445566" }, format: {}}))).status === "committed").toBe(true);

    expect(effectiveFormat(session, 0, 0)?.bgColor).toBe("#445566");
    expect(effectiveFormat(session, 1, 0)?.bgColor).toBe("#445566");
  });


  it("evaluates two-color scale rules with numeric stop values", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "0"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "25"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 2, col: 0, input: "50"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 3, col: 0, input: "75"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 4, col: 0, input: "100"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 4, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "colorScale",
        minColor: "#000",
        min: { type: "number", value: 25 },
        maxColor: "#fff",
        max: { type: "number", value: 75 },
      }, format: {}}))).status === "committed").toBe(true);

    const rule = session.snapshot().workbook.sheet(sheetId).conditionalFormats?.[0];
    expect(rule?.condition).toEqual({
      type: "colorScale",
      minColor: "#000000",
      min: { type: "number", value: 25 },
      maxColor: "#ffffff",
      max: { type: "number", value: 75 },
    });
    expect(effectiveFormat(session, 0, 0)?.bgColor).toBe("#000000");
    expect(effectiveFormat(session, 1, 0)?.bgColor).toBe("#000000");
    expect(effectiveFormat(session, 2, 0)?.bgColor).toBe("#808080");
    expect(effectiveFormat(session, 3, 0)?.bgColor).toBe("#ffffff");
    expect(effectiveFormat(session, 4, 0)?.bgColor).toBe("#ffffff");
  });


  it("evaluates two-color scale rules with percent and percentile stop values", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "0"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "25"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 2, col: 0, input: "50"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 3, col: 0, input: "75"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 4, col: 0, input: "100"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 4, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "colorScale",
        minColor: "#000",
        min: { type: "percent", value: 25 },
        maxColor: "#fff",
        max: { type: "percentile", value: 75 },
      }, format: {}}))).status === "committed").toBe(true);

    const rule = session.snapshot().workbook.sheet(sheetId).conditionalFormats?.[0];
    expect(rule?.condition).toEqual({
      type: "colorScale",
      minColor: "#000000",
      min: { type: "percent", value: 25 },
      maxColor: "#ffffff",
      max: { type: "percentile", value: 75 },
    });
    expect(effectiveFormat(session, 0, 0)?.bgColor).toBe("#000000");
    expect(effectiveFormat(session, 1, 0)?.bgColor).toBe("#000000");
    expect(effectiveFormat(session, 2, 0)?.bgColor).toBe("#808080");
    expect(effectiveFormat(session, 3, 0)?.bgColor).toBe("#ffffff");
    expect(effectiveFormat(session, 4, 0)?.bgColor).toBe("#ffffff");
  });


  it("evaluates two-color scale rules with formula stop values", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "0"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "50"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 2, col: 0, input: "100"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 1, input: "25"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 2, input: "75"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 2, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "colorScale",
        minColor: "#000",
        min: { type: "formula", value: { kind: "formula", formula: "=B1" } },
        maxColor: "#fff",
        max: { type: "formula", value: { kind: "formula", formula: "=C1" } },
      }, format: {}}))).status === "committed").toBe(true);

    expect(effectiveFormat(session, 0, 0)?.bgColor).toBe("#000000");
    expect(effectiveFormat(session, 1, 0)?.bgColor).toBe("#808080");
    expect(effectiveFormat(session, 2, 0)?.bgColor).toBe("#ffffff");
  });


  it("rejects invalid color-scale formula stops", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "0"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 0, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "colorScale",
        minColor: "#000",
        min: { type: "formula", value: { kind: "formula", formula: "=B1+" } },
        maxColor: "#fff",
      }, format: {}}))).status === "committed").toBe(false);
    expect(session.snapshot().workbook.sheet(sheetId).conditionalFormats ?? []).toEqual([]);

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "colorScale",
        minColor: "#000",
        min: { type: "percent", value: -1 },
        maxColor: "#fff",
      }, format: {}}))).status === "committed").toBe(false);
    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "colorScale",
        minColor: "#000",
        mid: { type: "percentile", value: 50 },
        maxColor: "#fff",
      }, format: {}}))).status === "committed").toBe(false);
    expect(session.snapshot().workbook.sheet(sheetId).conditionalFormats ?? []).toEqual([]);
  });


  it("evaluates three-color scale conditional format rules", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "0"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "25"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 2, col: 0, input: "50"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 3, col: 0, input: "75"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 4, col: 0, input: "100"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 4, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "colorScale",
        minColor: "#000",
        midColor: "#f00",
        maxColor: "#fff",
      }, format: {}}))).status === "committed").toBe(true);

    const rule = session.snapshot().workbook.sheet(sheetId).conditionalFormats?.[0];
    expect(rule?.condition).toEqual({
      type: "colorScale",
      minColor: "#000000",
      midColor: "#ff0000",
      maxColor: "#ffffff",
    });
    expect(effectiveFormat(session, 0, 0)?.bgColor).toBe("#000000");
    expect(effectiveFormat(session, 1, 0)?.bgColor).toBe("#800000");
    expect(effectiveFormat(session, 2, 0)?.bgColor).toBe("#ff0000");
    expect(effectiveFormat(session, 3, 0)?.bgColor).toBe("#ff8080");
    expect(effectiveFormat(session, 4, 0)?.bgColor).toBe("#ffffff");
  });


  it("evaluates three-color scale rules with explicit midpoint stops", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "0"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "25"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 2, col: 0, input: "50"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 3, col: 0, input: "75"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 4, col: 0, input: "100"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 1, input: "25"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 4, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "colorScale",
        minColor: "#000",
        midColor: "#f00",
        mid: { type: "formula", value: { kind: "formula", formula: "=B1" } },
        maxColor: "#fff",
      }, format: {}}))).status === "committed").toBe(true);

    const rule = session.snapshot().workbook.sheet(sheetId).conditionalFormats?.[0];
    expect(rule?.condition).toEqual({
      type: "colorScale",
      minColor: "#000000",
      midColor: "#ff0000",
      mid: { type: "formula", value: { kind: "formula", formula: "=B1" } },
      maxColor: "#ffffff",
    });
    expect(effectiveFormat(session, 0, 0)?.bgColor).toBe("#000000");
    expect(effectiveFormat(session, 1, 0)?.bgColor).toBe("#ff0000");
    expect(effectiveFormat(session, 2, 0)?.bgColor).toBe("#ff5555");
    expect(effectiveFormat(session, 4, 0)?.bgColor).toBe("#ffffff");
  });


  it("evaluates data bar conditional format rules with automatic stops", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "0"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "25"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 2, col: 0, input: "50"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 3, col: 0, input: "100"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 4, col: 0, input: "-20"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 5, col: 0, input: "Text"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 5, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "dataBar", color: "#4f86f7" }, format: {}}))).status === "committed").toBe(true);

    const rule = session.snapshot().workbook.sheet(sheetId).conditionalFormats?.[0];
    expect(rule?.condition).toEqual({
      type: "dataBar",
      color: "#4f86f7",
    });
    expect(rule?.format).toEqual({});
    expect(effectiveFormat(session, 0, 0)?.dataBar).toEqual({
      color: "#4f86f7",
      ratio: 0,
      axisRatio: 1 / 6,
      axisColor: "#6b7280",
      direction: "positive",
      showValue: true,
    });
    expect(effectiveFormat(session, 1, 0)?.dataBar).toEqual({
      color: "#4f86f7",
      ratio: 0.25,
      axisRatio: 1 / 6,
      axisColor: "#6b7280",
      direction: "positive",
      showValue: true,
    });
    expect(effectiveFormat(session, 2, 0)?.dataBar).toEqual({
      color: "#4f86f7",
      ratio: 0.5,
      axisRatio: 1 / 6,
      axisColor: "#6b7280",
      direction: "positive",
      showValue: true,
    });
    expect(effectiveFormat(session, 3, 0)?.dataBar).toEqual({
      color: "#4f86f7",
      ratio: 1,
      axisRatio: 1 / 6,
      axisColor: "#6b7280",
      direction: "positive",
      showValue: true,
    });
    expect(effectiveFormat(session, 4, 0)?.dataBar).toEqual({
      color: "#ea4335",
      ratio: 1,
      axisRatio: 1 / 6,
      axisColor: "#6b7280",
      direction: "negative",
      showValue: true,
    });
    expect(effectiveFormat(session, 5, 0)?.dataBar).toBeUndefined();
  });


  it("evaluates data bar rules with explicit stops and hidden values", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "0"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "25"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 2, col: 0, input: "50"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 3, col: 0, input: "100"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 1, input: "25"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 2, input: "75"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 3, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "dataBar",
        color: "#34a853",
        min: { type: "formula", value: { kind: "formula", formula: "=B1" } },
        max: { type: "formula", value: { kind: "formula", formula: "=C1" } },
        showValue: false,
      }, format: {}}))).status === "committed").toBe(true);

    expect(effectiveFormat(session, 1, 0)?.dataBar).toEqual({
      color: "#34a853",
      ratio: 0,
      axisRatio: 0,
      axisColor: "#6b7280",
      direction: "positive",
      showValue: false,
    });
    expect(effectiveFormat(session, 2, 0)?.dataBar).toEqual({
      color: "#34a853",
      ratio: 0.5,
      axisRatio: 0,
      axisColor: "#6b7280",
      direction: "positive",
      showValue: false,
    });
    expect(effectiveFormat(session, 3, 0)?.dataBar).toEqual({
      color: "#34a853",
      ratio: 1,
      axisRatio: 0,
      axisColor: "#6b7280",
      direction: "positive",
      showValue: false,
    });
  });


  it("evaluates data bar rules with automatic zero axis and negative colors", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "-100"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "-50"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 2, col: 0, input: "0"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 3, col: 0, input: "50"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 4, col: 0, input: "100"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 4, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "dataBar",
        color: "#4f86f7",
        negativeColor: "#fbbc04",
        axisColor: "#111827",
      }, format: {}}))).status === "committed").toBe(true);

    const rule = session.snapshot().workbook.sheet(sheetId).conditionalFormats?.[0];
    expect(rule?.condition).toEqual({
      type: "dataBar",
      color: "#4f86f7",
      negativeColor: "#fbbc04",
      axisColor: "#111827",
    });
    expect(effectiveFormat(session, 0, 0)?.dataBar).toEqual({
      color: "#fbbc04",
      ratio: 1,
      axisRatio: 0.5,
      axisColor: "#111827",
      direction: "negative",
      showValue: true,
    });
    expect(effectiveFormat(session, 1, 0)?.dataBar).toEqual({
      color: "#fbbc04",
      ratio: 0.5,
      axisRatio: 0.5,
      axisColor: "#111827",
      direction: "negative",
      showValue: true,
    });
    expect(effectiveFormat(session, 2, 0)?.dataBar).toEqual({
      color: "#4f86f7",
      ratio: 0,
      axisRatio: 0.5,
      axisColor: "#111827",
      direction: "positive",
      showValue: true,
    });
    expect(effectiveFormat(session, 3, 0)?.dataBar).toEqual({
      color: "#4f86f7",
      ratio: 0.5,
      axisRatio: 0.5,
      axisColor: "#111827",
      direction: "positive",
      showValue: true,
    });
  });


  it("rejects invalid data bar stop values", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "1"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 0, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "dataBar",
        color: "#4f86f7",
        min: { type: "percent", value: -1 },
      }, format: {}}))).status === "committed").toBe(false);
    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "dataBar",
        color: "#4f86f7",
        max: { type: "percentile", value: 101 },
      }, format: {}}))).status === "committed").toBe(false);
    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "dataBar", color: "not-a-color" }, format: {}}))).status === "committed").toBe(false);
    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "dataBar", color: "#4f86f7", negativeColor: "not-a-color" }, format: {}}))).status === "committed").toBe(false);
    expect(session.snapshot().workbook.sheet(sheetId).conditionalFormats ?? []).toEqual([]);
  });


  it("evaluates top ranked value conditional format rules with ties", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "100"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "90"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 2, col: 0, input: "90"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 3, col: 0, input: "80"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 4, col: 0, input: "Text"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 4, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "rankedValues", direction: "top", mode: "count", value: 2 }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(true);

    expect(effectiveFormat(session, 0, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(session, 1, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(session, 2, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(session, 3, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(session, 4, 0)?.bgColor).toBeUndefined();
  });


  it("evaluates bottom ranked value percentage rules with ties", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "1"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "2"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 2, col: 0, input: "2"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 3, col: 0, input: "3"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 4, col: 0, input: "4"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 4, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "rankedValues", direction: "bottom", mode: "percent", value: 40 }, format: { textColor: "#0b8043" }}))).status === "committed").toBe(true);

    expect(effectiveFormat(session, 0, 0)?.textColor).toBe("#0b8043");
    expect(effectiveFormat(session, 1, 0)?.textColor).toBe("#0b8043");
    expect(effectiveFormat(session, 2, 0)?.textColor).toBe("#0b8043");
    expect(effectiveFormat(session, 3, 0)?.textColor).toBeUndefined();
    expect(effectiveFormat(session, 4, 0)?.textColor).toBeUndefined();
  });


  it("rejects invalid ranked value conditional format rules", async () => {
    const { session } = createFixture();

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "rankedValues", direction: "top", mode: "count", value: 0 }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(false);
    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "rankedValues", direction: "bottom", mode: "percent", value: 101 }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(false);
  });


  it("evaluates average value conditional format rules", async () => {
    const cases: Array<{
      operator: "aboveAverage" | "belowAverage" | "atOrAboveAverage" | "atOrBelowAverage";
      expectedRows: number[];
      name: string;
    }> = [
      { name: "above average", operator: "aboveAverage", expectedRows: [2, 3] },
      { name: "below average", operator: "belowAverage", expectedRows: [0, 1] },
      { name: "at or above average", operator: "atOrAboveAverage", expectedRows: [1, 2] },
      { name: "at or below average", operator: "atOrBelowAverage", expectedRows: [0, 1] },
    ];

    for (const { operator, expectedRows, name } of cases) {
      const {session} = createFixture();
      const sheetId = activeSheetId(session);

      if (operator === "aboveAverage" || operator === "belowAverage") {
        await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "1"}]});
        await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "2"}]});
        await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 2, col: 0, input: "3"}]});
        await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 3, col: 0, input: "4"}]});
        await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 4, col: 0, input: "Text"}]});
        session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 4, col: 0 }}]});
      } else {
        await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "1"}]});
        await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "2"}]});
        await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 2, col: 0, input: "3"}]});
        await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 3, col: 0, input: "Text"}]});
        session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 3, col: 0 }}]});
      }

      expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "averageValues", operator }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(true);

      for (let row = 0; row <= 4; row += 1) {
        expect(effectiveFormat(session, row, 0)?.bgColor, `${name} row ${row}`).toBe(
          expectedRows.includes(row) ? "#fce8e6" : undefined,
        );
      }
    }
  });


  it("does not apply average value rules when there are no numeric cells", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "Text"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 1, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "averageValues", operator: "aboveAverage" }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(true);
    expect(effectiveFormat(session, 0, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(session, 1, 0)?.bgColor).toBeUndefined();
  });


  it("evaluates custom formula conditional format rules relative to the apply range", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "4"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "8"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 1, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "formula", formula: "=A1>5" }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(true);

    expect(session.snapshot().workbook.sheet(sheetId).conditionalFormats?.[0]?.condition).toEqual({
      type: "formula",
      formula: "=A1>5",
    });
    expect(effectiveFormat(session, 0, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(session, 1, 0)?.bgColor).toBe("#fce8e6");
  });


  it("honors mixed absolute references in custom formula conditional formats", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "Done"}]});
    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 1, col: 0, input: "Todo"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 1, col: 2 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "formula", formula: '=$A1="Done"' }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(true);

    expect(effectiveFormat(session, 0, 0)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(session, 0, 1)?.bgColor).toBe("#fce8e6");
    expect(effectiveFormat(session, 1, 0)?.bgColor).toBeUndefined();
    expect(effectiveFormat(session, 1, 1)?.bgColor).toBeUndefined();
  });


  it("treats custom formula errors as non-matches", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "8"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 0, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: { type: "formula", formula: "=1/0" }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(true);

    expect(effectiveFormat(session, 0, 0)?.bgColor).toBeUndefined();
  });


  it("evaluates explicit date conditional format rules by date portion", async () => {
    const cases: Array<{
      condition: ConditionalFormatCondition;
      expected: boolean;
      name: string;
    }> = [
      {
        name: "date is",
        condition: { type: "date", operator: "dateIs", value: buildDateSerial(2026, 4, 28) },
        expected: true,
      },
      {
        name: "date before",
        condition: { type: "date", operator: "dateBefore", value: buildDateSerial(2026, 4, 29) },
        expected: true,
      },
      {
        name: "date on or before",
        condition: { type: "date", operator: "dateOnOrBefore", value: buildDateSerial(2026, 4, 28) },
        expected: true,
      },
      {
        name: "date after",
        condition: { type: "date", operator: "dateAfter", value: buildDateSerial(2026, 4, 27) },
        expected: true,
      },
      {
        name: "date on or after",
        condition: { type: "date", operator: "dateOnOrAfter", value: buildDateSerial(2026, 4, 28) },
        expected: true,
      },
      {
        name: "date after false",
        condition: { type: "date", operator: "dateAfter", value: buildDateSerial(2026, 4, 28) },
        expected: false,
      },
    ];

    for (const { condition, expected, name } of cases) {
      const {session} = createFixture();
      const sheetId = activeSheetId(session);

      await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "2026-04-28 13:30"}]});
      session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 0, col: 0 }}]});
      expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: condition, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(true);
      expect(effectiveFormat(session, 0, 0)?.bgColor, name).toBe(
        expected ? "#fce8e6" : undefined,
      );
    }
  });


  it("evaluates date formula operands", async () => {
    const {session} = createFixture();
    const sheetId = activeSheetId(session);

    await session.execute({kind: "cells.write", sheetId: sheetId, writes: [{row: 0, col: 0, input: "2026-04-28"}]});
    session.select(activeSheetId(session), {activeCell: { row: 0, col: 0 }, ranges: [{start: { row: 0, col: 0 }, end: { row: 0, col: 0 }}]});

    expect((await session.execute(createWorkbookConditionalFormatCommand(session.snapshot(), {condition: {
        type: "date",
        operator: "dateAfter",
        value: { kind: "formula", formula: "=DATE(2026,4,27)" },
      }, format: { bgColor: "#fce8e6" }}))).status === "committed").toBe(true);

    expect(effectiveFormat(session, 0, 0)?.bgColor).toBe("#fce8e6");
  });
