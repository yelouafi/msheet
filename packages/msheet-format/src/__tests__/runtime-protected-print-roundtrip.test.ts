import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";

it.each(["legacy", "modern"] as const)("preserves imported %s protection metadata and custom print settings", async kind => {
  const runtime = createWorkbookRuntime({rows: 30, cols: 12}, error => {throw error;});
  try {
    const document = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    const verifier = kind === "legacy" ? {kind, hash: "ABCD"} :
      {kind, algorithm: "SHA-512", hashValue: "YWJjZA==", saltValue: "ZWZnaA==", spinCount: 100000};
    const sheet = document.sheets["sheet-1"];
    sheet.protection = {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS,
      insertColumns: true, deleteRows: true, editObjects: true}, verifier,
      editableRanges: [{name: "PasswordInputs", ranges: [
        {start: {row: 1, col: 1}, end: {row: 3, col: 2}},
        {start: {row: 6, col: 4}, end: {row: 8, col: 5}},
      ], access: {kind: "password", verifier}}]};
    sheet.printSettings = {orientation: "landscape", paperSize: {kind: "custom", widthMm: 210, heightMm: 297},
      margins: {kind: "custom", topMm: 12.7, rightMm: 25.4, bottomMm: 12.7, leftMm: 25.4},
      scaling: {kind: "percentage", percentage: 73}, printGridlines: true, printHeadings: true,
      printArea: [{start: {row: 0, col: 0}, end: {row: 20, col: 8}}],
      manualRowBreaks: [5, 15], manualColumnBreaks: [3, 7],
      repeatRows: {start: 0, end: 1}, repeatColumns: {start: 0, end: 0},
      headerFooter: {header: {left: {kind: "text", text: "R&D — résumé"}, center: {kind: "workbook-name"}, right: {kind: "time"}},
        footer: {left: {kind: "date"}, center: {kind: "page-number"}, right: {kind: "page-count"}}}};
    // Verifiers arrive through file loading; protect commands intentionally do
    // not create credentials. Exercise that public admission path first.
    const loaded = loadWorkbookRuntime(document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      const before = loaded.runtime.snapshot(), source = before.document(), adapter = new RuntimeMsheetFormatAdapter({});
      const exported = await adapter.export(source), imported = await adapter.import(exported.bytes);
      expect(exported.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
      expect(imported.document.sheets["sheet-1"].protection).toEqual(source.sheets["sheet-1"].protection);
      expect(imported.document.sheets["sheet-1"].printSettings).toEqual(source.sheets["sheet-1"].printSettings);
      expect(imported.document).toEqual(source);
      const reopened = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
      expect(reopened.status).toBe("loaded");
      if (reopened.status !== "loaded") throw Error(reopened.message);
      try {
        expect(await reopened.runtime.execute({kind: "sheet.unprotect", sheetId: "sheet-1"}))
          .toMatchObject({status: "rejected", code: "protectionVerificationRequired"});
        expect(reopened.runtime.snapshot().document()).toEqual(imported.document);
      } finally {reopened.runtime.dispose();}
      expect(loaded.runtime.snapshot()).toBe(before); expect(before.document()).toEqual(source);
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
