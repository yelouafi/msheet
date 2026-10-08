import {expect, it, vi} from "vitest";
import {parseXlsxWorkbook} from "../index";
import {createInteropAnnotationWorkbook, INTEROP_COMMENT_THREAD} from "./fixtures/runtime-interop-annotations";
vi.mock("@msheet/workbook", () => {throw Error("Current annotation fixtures must not load the old engine.");});
it("preserves both external-consumer notes including the note-only cell", async () => {
  const exported = await createInteropAnnotationWorkbook("notes"), parsed = await parseXlsxWorkbook(exported.bytes);
  expect(exported.warnings).toEqual([]); expect(parsed.warnings).toEqual([]);
  const sheet = parsed.document.sheets[parsed.document.sheetOrder[0]];
  expect(sheet.name).toBe("Notes");
  expect(sheet.cells["0,0"]).toMatchObject({input: "Reviewed value", note: {author: "Ada Lovelace", text: "First line\nSecond line — preserved"}});
  expect(sheet.cells["3,2"]).toMatchObject({input: "", value: null, note: {author: "Grace Hopper", text: "Note on an empty cell"}});
});
it("preserves the external-consumer thread's persons, mention, completion and reply", async () => {
  const exported = await createInteropAnnotationWorkbook("threaded-comments"), parsed = await parseXlsxWorkbook(exported.bytes);
  expect(exported.warnings).toEqual([]); expect(parsed.warnings).toEqual([]);
  const sheet = parsed.document.sheets[parsed.document.sheetOrder[0]];
  expect(sheet.name).toBe("Threaded Review");
  expect(sheet.cells["0,0"]).toMatchObject({input: "Reviewed value", commentThread: INTEROP_COMMENT_THREAD});
});
