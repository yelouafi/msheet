import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Delimited text must not load the legacy engine");});
vi.mock("../SpreadsheetSession", () => {throw Error("Delimited text must use the current session");});
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookDelimitedTextExportReadModel as read} from "../workbook-delimited-text";

it("exports displayed values, escaping, and the used region independent of selection", async () => {
  const session = createWorkbookSession({}, () => {});
  try {
    await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 2, col: 2, input: "10"}, {row: 2, col: 3, input: "=C3*2"},
      {row: 3, col: 2, input: 'hello, "world"\nsecond line'},
    ]});
    const before = session.snapshot();
    expect(read(before, ",")).toMatchObject({status: "available", sheetName: "Sheet1", text: '10,20\n"hello, ""world""\nsecond line",'});
    expect(read(before, "\t")).toMatchObject({text: '10\t20\n"hello, ""world""\nsecond line"\t'});
    expect(session.snapshot()).toBe(before);
    await session.execute({kind: "cells.format", sheetId: "sheet-1", writes: [{row: 2, col: 2, format: {displayFormat: "0.00"}}]});
    await session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", decimalSeparator: ",", thousandsSeparator: " "}});
    expect(read(session.snapshot(), ",")).toMatchObject({text: '"10,00",20\n"hello, ""world""\nsecond line",'});
    expect(read(before, ",")).toMatchObject({text: '10,20\n"hello, ""world""\nsecond line",'});
  } finally {session.dispose();}
});

it("exports empty sheets and merged anchors and bounds sparse extents", async () => {
  const session = createWorkbookSession({}, () => {});
  try {
    expect(read(session.snapshot(), ",")).toEqual({status: "available", sheetId: "sheet-1", sheetName: "Sheet1", text: ""});
    expect(read(session.snapshot(), "\t")).toEqual({status: "available", sheetId: "sheet-1", sheetName: "Sheet1", text: ""});
    await session.pasteText("anchor");
    await session.execute({kind: "cells.merge", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 0, col: 2}}, mode: "all", coveredContent: "reject"});
    expect(read(session.snapshot(), ",")).toMatchObject({text: "anchor,,"});
    await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 250000, col: 0, input: "far"}]});
    const before = session.snapshot();
    expect(read(before, ",")).toMatchObject({status: "unavailable", reason: "textLimit"});
    expect(session.snapshot()).toBe(before);
  } finally {session.dispose();}
});
