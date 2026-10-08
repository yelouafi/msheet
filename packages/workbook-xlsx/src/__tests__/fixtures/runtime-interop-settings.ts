import {createWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {DEFAULT_WORKSHEET_PRINT_SETTINGS} from "@msheet/core/print-settings";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import type {WorksheetPrintSettings} from "@msheet/core/types";
import {serializeRuntimeXlsxWorkbook} from "../../runtime";

export const INTEROP_PRINT_SETTINGS: WorksheetPrintSettings = {...DEFAULT_WORKSHEET_PRINT_SETTINGS, ...{
    orientation: "landscape",
    paperSize: { kind: "preset", id: "a3" },
    margins: { kind: "preset", id: "narrow" },
    scaling: { kind: "fit-width" },
    printGridlines: true,
    printHeadings: true,
    printArea: [
      { start: { row: 0, col: 0 }, end: { row: 10, col: 4 } },
      { start: { row: 12, col: 5 }, end: { row: 20, col: 7 } },
    ],
    manualRowBreaks: [8, 16],
    manualColumnBreaks: [4],
    repeatRows: { start: 0, end: 1 },
    repeatColumns: { start: 0, end: 0 },
    headerFooter: {
      header: {
        left: { kind: "text", text: "Internal report" },
        center: { kind: "sheet-name" },
      },
      footer: {
        center: { kind: "page-number" },
        right: { kind: "page-count" },
      },
    },
  }};

export async function createInteropSettingsWorkbook(kind: "print" | "protection") {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  const sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {
    const result = await runtime.execute(command);
    if (result.status !== "committed") throw Error(JSON.stringify(result));
  }
  try {
    await commit({kind: "sheet.rename", sheetId, name: kind === "print" ? "Print Layout" : "Protected Inputs"});
    if (kind === "print") {
      await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Report"}, {row: 20, col: 7, input: "End"}]});
      await commit({kind: "sheet.setPrintSettings", sheetId, settings: INTEROP_PRINT_SETTINGS});
    } else {
      await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Editable"}, {row: 1, col: 0, input: "=1+1"}]});
      await commit({kind: "cells.format", sheetId, writes: [
        {row: 0, col: 0, format: {locked: false}}, {row: 1, col: 0, format: {locked: true, hiddenFormula: true}},
      ]});
      await commit({kind: "sheet.protect", sheetId, definition: {
        permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, selectLockedCells: false, selectUnlockedCells: true,
          formatCells: true, sort: true, autoFilter: true},
        editableRanges: [{name: "OpenInputs", ranges: [{start: {row: 0, col: 1}, end: {row: 2, col: 2}}], access: {kind: "open"}}],
      }});
    }
    const before = runtime.snapshot(), document = before.document();
    const exported = await serializeRuntimeXlsxWorkbook(document);
    if (runtime.snapshot() !== before || JSON.stringify(runtime.snapshot().document()) !== JSON.stringify(document)) throw Error("Export mutated its source");
    return exported;
  } finally {runtime.dispose();}
}
