import {RuntimeWorkbookXlsxAdapter} from "@msheet/workbook-xlsx/runtime";
import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "@msheet/session";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {createWorkbookFileOpen} from "../workbook-file-open";
import {openPersistedWorkbookSession} from "../browser-persistence/workbook-session-persistence";
async function setup() {
  const host = await openPersistedWorkbookSession({backend: {load: async () => null, save: async () => {}}, runtime: {}, onError: () => {}, onState: () => {}});
  const source = createWorkbookSession({}, () => {}); await source.pasteText("new");
  const {bytes} = await new RuntimeMsheetFormatAdapter({}).export(source.snapshot().workbook.document()); source.dispose();
  const file = {size: bytes.length, arrayBuffer: async () => bytes.slice().buffer};
  return {host, file, files: createWorkbookFileOpen(host, {})};
}
it("keeps the current workbook on malformed input and replaces it on valid input", async () => {
  const {host, files, file} = await setup(); await host.session.pasteText("old"); const before = host.session.snapshot();
  await expect(files.open({size: 1, arrayBuffer: async () => new Uint8Array([0]).buffer})).rejects.toThrow(); expect(host.session.snapshot()).toBe(before);
  const loaded = await files.open(file); expect(loaded).toBe(host.session);
  expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("new");
  files.dispose(); host.dispose();
});
it("rejects a stale import after an intervening edit and ignores superseded requests", async () => {
  const {host, files, file} = await setup();
  let release!: (buffer: ArrayBuffer) => void;
  const delayed = {...file, arrayBuffer: () => new Promise<ArrayBuffer>(resolve => {release = resolve;})};
  const opening = files.open(delayed); await host.session.pasteText("keep"); release(await file.arrayBuffer());
  await expect(opening).rejects.toThrow("workbook changed"); expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("keep");
  const stale = files.open(delayed); await files.open(file); release(await file.arrayBuffer()); expect(await stale).toBeNull();
  const disposed = files.open(delayed); files.dispose(); release(await file.arrayBuffer()); expect(await disposed).toBeNull(); host.dispose();
});
it("rejects oversized files before allocating their bytes", async () => {
  const {host, files} = await setup(); const read = vi.fn(async () => new ArrayBuffer(0));
  await expect(files.open({size: 65 * 1024 * 1024, arrayBuffer: read})).rejects.toThrow("byte limit"); expect(read).not.toHaveBeenCalled();
  files.dispose(); host.dispose();
});

it("preserves an unsaved editor draft and history when a delayed import completes", async () => {
  const {host, files, file} = await setup();
  try {
    await host.session.pasteText("committed");
    let release!: (buffer: ArrayBuffer) => void;
    const opening = files.open({...file, arrayBuffer: () => new Promise<ArrayBuffer>(resolve => {release = resolve;})});
    host.session.beginEdit("unsaved draft");
    const before = host.session.snapshot();
    release(await file.arrayBuffer());
    await expect(opening).rejects.toThrow("workbook changed");
    expect(host.session.snapshot()).toBe(before);
    expect(before.history.undoDepth).toBe(1);
    expect(before.workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("committed");
  } finally {files.dispose(); host.dispose(); await host.flush();}
});

it("opens XLSX by extension or MIME type and retains diagnostics without losing the current workbook on failure", async () => {
  const {host, files} = await setup(), source = createWorkbookSession({}, () => {});
  await source.pasteText("xlsx");
  await source.execute({kind: "sheet.setDimensions", sheetId: "sheet-1", axis: "column", writes: [{index: 0, size: 140}]});
  const {bytes} = await new RuntimeWorkbookXlsxAdapter({}).export(source.snapshot().workbook.document());
  const file = {size: bytes.length, arrayBuffer: async () => bytes.slice().buffer};
  for (const metadata of [{name: "Data.XLSX"}, {type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}]) {
    expect(await files.open({...file, ...metadata})).toBe(host.session);
    expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("xlsx");
    expect(files.diagnostics).toContainEqual(expect.objectContaining({code: "dimensions-approximated", sheetName: "Sheet1"}));
  }
  const before = host.session.snapshot(), diagnostics = files.diagnostics;
  await expect(files.open({name: "Broken.xlsx", size: 1, arrayBuffer: async () => new Uint8Array([0]).buffer})).rejects.toThrow();
  expect(host.session.snapshot()).toBe(before); expect(files.diagnostics).toBe(diagnostics);
  source.dispose(); files.dispose(); host.dispose();
});


it("ignores a delayed open after New workbook and accepts a subsequent open", async () => {
  const {host, files, file} = await setup();
  let release!: (buffer: ArrayBuffer) => void;
  const opening = files.open({...file, arrayBuffer: () => new Promise<ArrayBuffer>(resolve => {release = resolve;})});
  const blank = host.createNewWorkbook(); files.cancelPending();
  await blank.pasteText("new workbook edit");
  const before = blank.snapshot(); release(await file.arrayBuffer());
  expect(await opening).toBeNull(); expect(host.session).toBe(blank); expect(blank.snapshot()).toBe(before);
  expect(await files.open(file)).toBe(host.session);
  expect(host.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("new");
  files.dispose(); host.dispose(); await host.flush();
});
