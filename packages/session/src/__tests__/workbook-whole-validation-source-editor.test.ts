import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import {createWorkbookDataValidationEditor} from "../workbook-data-validation-editor";
import {parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "@msheet/workbook-xlsx/runtime";
const id = "sheet-1";
const column = {start: {row: 0, col: 2}, end: {row: 1048575, col: 2}};

it.each(["en-US", "fr-FR"])("S1 source field parses one worksheet area in %s", async locale => {
  const session = createWorkbookSession({rows: 100, cols: 26}, () => {}), editor = createWorkbookDataValidationEditor(session);
  try {
    await session.execute({kind: "workbook.setSettings", settings: {locale}});
    expect(session.snapshot().workbook.settings.locale).toBe(locale);
    for (const text of ["C:C", "=$C:$C"]) expect(editor.parseRangeText(id, text)).toEqual(column);
    expect(editor.parseRangeText(id, "5:5")).toEqual({start: {row: 4, col: 0}, end: {row: 4, col: 16383}});
    expect(editor.parseRangeText(id, "C1:C5000")).toEqual({start: {row: 0, col: 2}, end: {row: 4999, col: 2}});
    for (const text of ["C:C,D:D", "C:C;D:D", "Sheet2!C:C", "C:C5", "XFE:XFE", "1048577:1048577"])
      expect(editor.parseRangeText(id, text)).toBeNull();
    expect(editor.parseRangeText("missing", "C:C")).toBeNull();
  } finally {editor.dispose(); session.dispose();}
});

it("S1 editing an imported whole-source rule's error message retains C:C", async () => {
  const seed = createWorkbookSession({rows: 100, cols: 26}, () => {});
  try {
    expect((await seed.execute({kind: "dataValidation.create", sheetId: id, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], condition: {kind: "list", source: {kind: "reference", formula: "=$C:$C"}, formulaAnchor: {row: 0, col: 0}},
      allowBlank: true, invalidBehavior: "reject",
    }})).status).toBe("committed");
    const imported = await parseRuntimeXlsxWorkbook((await serializeRuntimeXlsxWorkbook(seed.snapshot().workbook.document())).bytes);
    const loaded = loadWorkbookSession(imported.document, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    const session = loaded.session, editor = createWorkbookDataValidationEditor(session);
    try {
      const model = editor.read()!;
      expect(model.rules).toHaveLength(1);
      expect(model.activeRule?.condition).toEqual({kind: "list", source: {kind: "reference", formula: "=$C:$C"}, formulaAnchor: {row: 0, col: 0}});
      expect(await editor.dispatchCommand({kind: "applyListRule", source: editor.referenceSourceFromText(id, "C:C")!,
        allowBlank: true, invalidBehavior: "reject", errorMessage: {message: "Choose a listed value"}})).toEqual({ok: true, changed: true});
      expect(session.snapshot().workbook.sheet(id).dataValidationRules).toHaveLength(1);
      expect(session.snapshot().workbook.sheet(id).dataValidationRules![0]).toMatchObject({condition: {kind: "list", source: {kind: "reference", formula: "=$C:$C"}, formulaAnchor: {row: 0, col: 0}}, errorMessage: {message: "Choose a listed value"}});
    } finally {editor.dispose(); session.dispose();}
  } finally {seed.dispose();}
});

it.each([false, true])("authors absolute source text and preserves panel area (qualified=%s)", async qualified => {
  const session = createWorkbookSession({rows: 100, cols: 26}, () => {}), editor = createWorkbookDataValidationEditor(session);
  try {
    let sourceId = id;
    if (qualified) {
      expect((await session.execute({kind: "sheet.create", name: "Bob's Data"})).status).toBe("committed"); sourceId = "sheet-2";
    }
    expect((await session.execute({kind: "cells.write", sheetId: sourceId, writes: [{row: 1, col: 7, input: "one"}, {row: 2, col: 7, input: "two"}]})).status).toBe("committed");
    const source = editor.referenceSourceFromText(sourceId, "H1:H3")!;
    expect(source).toEqual({kind: "reference", formula: qualified ? "='Bob''s Data'!$H$1:$H$3" : "=$H$1:$H$3"});
    expect(await editor.dispatchCommand({kind: "applyListRule", source})).toEqual({ok: true, changed: true});
    expect(editor.read()?.sourceRange).toEqual({sheetId: sourceId, rangeText: "H1:H3"});
    expect(editor.read()?.activeRule?.condition).toEqual({kind: "list", source, formulaAnchor: {row: 0, col: 0}});
    expect(session.snapshot().workbook.dataValidation(id, {row: 0, col: 0})?.list).toEqual({values: ["one", "two"]});
  } finally {editor.dispose(); session.dispose();}
});
