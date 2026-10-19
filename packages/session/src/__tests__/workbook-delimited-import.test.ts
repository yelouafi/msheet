import {contactsCsv} from "../../../../docs/fixtures/spreadsheet-readiness/read.mjs";
import {expect, it} from "vitest";
import {parseDelimitedText} from "@msheet/core/delimited-text";
import {createWorkbookSession, loadWorkbookSession, getWorkbookDelimitedTextExportReadModel,
  getWorkbookDelimitedTextImportPreview} from "../runtime";

it("imports retained contacts with selected text columns, exact history and stored types after reload/reimport", async () => {
  const raw = contactsCsv;
  const rows = parseDelimitedText(raw, {delimiter: ",", preserveFieldLineEndings: true});
  expect(rows).toHaveLength(3);
  const session = createWorkbookSession({}, () => {}), options = {columnTypes: ["text", "text", "text", "automatic"] as const};
  try {
    const before = session.snapshot();
    expect(await session.importRows("contacts", rows, options)).toMatchObject({status: "committed"});
    const after = session.snapshot(), id = after.activeSheetId;
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(after.workbook.cell(id, {row: 1, col: 0})).toMatchObject({value: "00123", source: {kind: "text"}});
    expect(after.workbook.cell(id, {row: 1, col: 1})).toMatchObject({value: "+441234567890", source: {kind: "text"}});
    expect(after.workbook.cell(id, {row: 1, col: 2})).toMatchObject({value: "=1+1", source: {kind: "text"}});
    expect(after.workbook.cell(id, {row: 2, col: 1})).toMatchObject({value: "0123456789", source: {kind: "text"}});
    expect(after.workbook.cell(id, {row: 2, col: 2})).toMatchObject({value: "TRUE", source: {kind: "text"}});
    expect(after.workbook.cell(id, {row: 1, col: 3})?.value).toBe("one\ntwo");
    expect(after.workbook.cell(id, {row: 2, col: 3})?.value).toBe("München, 東京");
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    const loaded = loadWorkbookSession(after.workbook.document(), {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      loaded.session.activateSheet(id);
      expect(loaded.session.snapshot().workbook.document()).toEqual(after.workbook.document());
      const exported = getWorkbookDelimitedTextExportReadModel(loaded.session.snapshot(), ",");
      expect(exported.status).toBe("available"); if (exported.status !== "available") throw Error("Expected CSV export");
      expect(exported.text).toBe(raw.trimEnd());
      expect(await loaded.session.importRows("reimport", parseDelimitedText(exported.text, {delimiter: ",", preserveFieldLineEndings: true}), options))
        .toMatchObject({status: "committed"});
      const reimported = loaded.session.snapshot();
      expect(reimported.workbook.document().sheets[reimported.activeSheetId].cells)
        .toEqual(after.workbook.document().sheets[id].cells);
    } finally {loaded.session.dispose();}
  } finally {session.dispose();}
});

it("uses queued locale settings for Automatic columns while Text stays exact", async () => {
  const session = createWorkbookSession({}, () => {});
  try {
    const settings = session.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ",", thousandsSeparator: " "}});
    const pending = session.importRows("locale", [["1,5", "VRAI", "00123", "=1+1"]], {columnTypes: ["automatic", "automatic", "text", "automatic"]});
    await settings;
    expect(await pending).toMatchObject({status: "committed"});
    const snapshot = session.snapshot(), id = snapshot.activeSheetId;
    expect(snapshot.workbook.cell(id, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 1.5});
    expect(snapshot.workbook.cell(id, {row: 0, col: 1})?.value).toBe(true);
    expect(snapshot.workbook.cell(id, {row: 0, col: 2})?.value).toBe("00123");
    expect(snapshot.workbook.cell(id, {row: 0, col: 3})?.value).toBe("=1+1");
  } finally {session.dispose();}
});

it("captures session import choices with their raw rows before queued execution", async () => {
  const session = createWorkbookSession({}, () => {});
  try {
    const rows = [["00123", "=1+1"]], columnTypes: ("automatic" | "text")[] = ["text", "automatic"];
    const options = {columnTypes, importFormulas: false};
    const pending = session.importRows("captured", rows, options);
    rows[0][0] = "changed"; columnTypes[0] = "automatic"; options.importFormulas = true;
    expect(await pending).toMatchObject({status: "committed"});
    const snapshot = session.snapshot(), id = snapshot.activeSheetId;
    expect(snapshot.workbook.cell(id, {row: 0, col: 0})).toMatchObject({value: "00123", source: {kind: "text"}});
    expect(snapshot.workbook.cell(id, {row: 0, col: 1})).toMatchObject({value: "=1+1", source: {kind: "text"}});
  } finally {session.dispose();}
});

it("preserves embedded file line endings through CSV and TSV export and reimport", async () => {
  const session = createWorkbookSession({}, () => {});
  try {
    expect(await session.importRows("lines", [["one\r\ntwo\rthree\nfour"]], {columnTypes: ["text"]})).toMatchObject({status: "committed"});
    for (const delimiter of ["," as const, "\t" as const]) {
      const exported = getWorkbookDelimitedTextExportReadModel(session.snapshot(), delimiter);
      expect(exported).toMatchObject({status: "available", text: '"one\r\ntwo\rthree\nfour"'});
      if (exported.status !== "available") throw Error("Expected export");
      expect(parseDelimitedText(exported.text, {delimiter, preserveFieldLineEndings: true})).toEqual([["one\r\ntwo\rthree\nfour"]]);
    }
  } finally {session.dispose();}
});

it("bounds raw preview by rows, columns and characters without interpreting source strings", () => {
  const rows = Array.from({length: 30}, () => ["x".repeat(1000), "00123", "+441234567890", "=1+1", "TRUE", "2026-10-19", "12.5", "one\ntwo", "東京", "last"]);
  const first = getWorkbookDelimitedTextImportPreview(rows), next = getWorkbookDelimitedTextImportPreview(rows, 8);
  expect(first).toMatchObject({rowCount: 30, columnCount: 10, start: 0, end: 8});
  expect(first.columns).toEqual([0, 1, 2, 3, 4, 5, 6, 7]);
  expect(first.rows).toHaveLength(10);
  expect(first.rows[0]).toHaveLength(8);
  expect(first.rows[0][0]).toBe("x".repeat(160) + "…");
  expect(first.rows[0].slice(1, 7)).toEqual(["00123", "+441234567890", "=1+1", "TRUE", "2026-10-19", "12.5"]);
  expect(next.columns).toEqual([8, 9]);
  expect(next.rows[0]).toEqual(["東京", "last"]);
  expect(rows[0][0]).toHaveLength(1000);
  expect(getWorkbookDelimitedTextImportPreview([])).toMatchObject({columnCount: 0, rowCount: 0, rows: [], columns: []});
});
