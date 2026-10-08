import {expect, it} from "vitest";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

it.each(["wrap", "clip"] as const)("round-trips authored cell metadata with %s text", async wrapStyle => {
  const runtime = createWorkbookRuntime({}, () => {}), sheetId = "sheet-1";
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "42.5"}]})).status).toBe("committed");
    const format = {bold: true, italic: true, underline: true, strikethrough: true,
      fontFamily: "Arial", fontSize: 16, textColor: "#123456", bgColor: "#abcdef",
      align: "right" as const, verticalAlign: "middle" as const, indent: 2, wrapStyle,
      displayFormat: "0.00", locked: false, hiddenFormula: true};
    expect((await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format}]})).status).toBe("committed");
    const personId = "11111111-1111-4111-8111-111111111111";
    const rootId = "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa";
    const commentThread = {
      persons: [{id: personId, displayName: "Ada", userId: "ada@example.com", providerId: "Example"}],
      comments: [
        {id: rootId, personId, createdAt: "2026-09-29T10:00:00.000Z", text: "Ada review", done: true,
          mentions: [{id: "cccccccc-cccc-4ccc-8ccc-cccccccccccc", personId, startIndex: 0, length: 3}]},
        {id: "bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb", parentId: rootId, personId,
          createdAt: "2026-09-29T11:00:00.000Z", text: "Réponse ✓"},
      ],
    };
    const note = {author: "Ada", text: "Note\nsecond line"};
    const hyperlink = {kind: "external" as const, target: "https://example.com/review", location: "section",
      tooltip: "Review details", display: "Link metadata"};
    // Also attach to an otherwise empty cell: annotation ownership must not
    // depend on nonblank-value enumeration during export.
    expect((await runtime.execute({kind: "cells.annotate", sheetId, writes: [
      {row: 0, col: 0, note, hyperlink, commentThread}, {row: 4, col: 3, note, hyperlink},
    ]})).status).toBe("committed");
    const before = runtime.snapshot(), document = before.document();
    const adapter = new RuntimeWorkbookXlsxAdapter({});
    const exported = await adapter.export(document);
    expect(exported.diagnostics).toEqual(wrapStyle === "clip" ? [{severity: "warning", code: "unsupported-cell-style",
      message: "Clip text behavior is exported as ordinary unwrapped text.", sheetName: "Sheet1"}] : []);
    const imported = await adapter.import(exported.bytes);
    expect(imported.diagnostics).toEqual([]);
    const cells = imported.document.sheets["sheet-1"].cells;
    const cell = cells.find(cell => cell.row === 0 && cell.col === 0)!.data;
    const {wrapStyle: _wrap, ...rest} = format;
    expect(cell.format).toEqual({...rest, ...(wrapStyle === "wrap" ? {wrapStyle: "wrap"} : {})});
    expect(cell.content).toMatchObject({kind: "literal", value: {kind: "number", value: 42.5}});
    expect(cell.note).toEqual(note);
    expect(cell.hyperlink).toEqual(hyperlink);
    expect(cell.commentThread).toEqual(commentThread);
    const blank = cells.find(cell => cell.row === 4 && cell.col === 3)!.data;
    expect(blank.content).toMatchObject({kind: "literal", value: null});
    expect(blank.note).toEqual(note);
    expect(blank.hyperlink).toEqual(hyperlink);
    expect(runtime.snapshot()).toBe(before);
    expect(before.document()).toEqual(document);
  } finally {runtime.dispose();}
});
