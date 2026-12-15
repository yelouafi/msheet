import {RuntimeWorkbookXlsxAdapter} from "@msheet/workbook-xlsx/runtime";
import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "@msheet/session";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {createWorkbookFileDownload} from "../workbook-file-download";
it("downloads the captured committed version without changing workbook history or drafts", async () => {
  const session = createWorkbookSession({}, () => {}); await session.pasteText("42\t=1+2");
  session.beginEdit("unsaved draft"); const before = session.snapshot();
  let bytes!: Uint8Array;
  const save = createWorkbookFileDownload(session, {}, (data, name, mime) => {bytes = data; expect(name).toBe("Workbook.msheet"); expect(mime).toBe("application/vnd.msheet");});
  await save(); expect(session.snapshot()).toBe(before);
  const imported = await new RuntimeMsheetFormatAdapter({}).import(bytes);
  const loaded = loadWorkbookSession(imported.document, {}, () => {}); expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  expect(loaded.session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(loaded.session.snapshot().editing).toBeNull();
  loaded.session.dispose(); session.dispose();
});
it("propagates download errors without changing the workbook", async () => {
  const session = createWorkbookSession({}, () => {}), before = session.snapshot();
  const save = createWorkbookFileDownload(session, {}, () => {throw new Error("download blocked");});
  await expect(save()).rejects.toThrow("download blocked"); expect(session.snapshot()).toBe(before); session.dispose();
});

it("downloads XLSX from the version captured before lazy adapter loading", async () => {
  const session = createWorkbookSession({}, () => {}); await session.pasteText("42");
  let bytes!: Uint8Array;
  const save = createWorkbookFileDownload(session, {}, (data, name, mime) => {bytes = data; expect(name).toBe("Workbook.xlsx"); expect(mime).toContain("spreadsheetml");});
  const pending = save("xlsx"); await session.pasteText("99");
  await pending;
  expect((await new RuntimeWorkbookXlsxAdapter({}).import(bytes)).document.sheets["sheet-1"].cells.find(cell => cell.row === 0 && cell.col === 0)?.data.content).toMatchObject({kind: "literal", value: {kind: "number", value: 42}});
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("99"); session.dispose();
});


it("uses the host workbook name with each format's extension", async () => {
  const session = createWorkbookSession({}, () => {}), names: string[] = [];
  const save = createWorkbookFileDownload(session, {}, (_bytes, name) => {names.push(name);}, "Lifecycle");
  await save(); await save("xlsx"); expect(names).toEqual(["Lifecycle.msheet", "Lifecycle.xlsx"]); session.dispose();
});
