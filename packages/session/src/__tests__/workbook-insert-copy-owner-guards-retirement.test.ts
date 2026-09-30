import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookSession} from "../runtime";
it.each((["merge", "table", "spill", "pivot"] as const).flatMap(restriction => (["down", "right"] as const).map(shift => ({restriction, shift}))))(
  "rejects original copied $shift lane splitting a $restriction", async ({restriction, shift}) => {
    const s = createWorkbookSession({rows: 10, cols: 10, ...(restriction === "spill" ? {formulaFunctionPacks: FORMULA_FUNCTION_PACKS} : {})}, error => {throw error;});
    const source = "sheet-1"; let destination = source, target = {row: 1, col: 1};
    try {
      expect(await s.execute({kind: "cells.write", sheetId: source, writes: [{row: 7, col: 7, input: "copy source"}]})).toMatchObject({status: "committed"});
      if (restriction === "merge") {
        const range = {start: target, end: shift === "down" ? {row: 1, col: 2} : {row: 2, col: 1}};
        expect(await s.execute({kind: "cells.merge", sheetId: source, range, mode: "all", coveredContent: "reject"})).toMatchObject({status: "committed"});
        expect(Object.values(s.snapshot().workbook.sheet(source).merges)).toContainEqual(range);
      } else if (restriction === "table") {
        expect(await s.execute({kind: "cells.write", sheetId: source, writes: [{row: 1, col: 1, input: "Name"}, {row: 1, col: 2, input: "Value"}, {row: 2, col: 1, input: "Tea"}, {row: 2, col: 2, input: "2"}]})).toMatchObject({status: "committed"});
        const range = {start: target, end: {row: 3, col: 2}};
        expect(await s.execute({kind: "table.create", sheetId: source, ...range, hasHeaders: true})).toMatchObject({status: "committed"});
        expect(Object.values(s.snapshot().workbook.document().tables)[0].range).toEqual(range); target = {row: 2, col: 1};
      } else if (restriction === "spill") {
        expect(await s.execute({kind: "cells.write", sheetId: source, writes: [{row: 0, col: 1, input: "=SEQUENCE(2,2)"}]})).toMatchObject({status: "committed"});
        expect(s.snapshot().workbook.cell(source, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 1});
        expect(s.snapshot().workbook.cell(source, target)?.value).toEqual({kind: "number", value: 3});
        expect(s.snapshot().workbook.cell(source, {row: 1, col: 2})?.value).toEqual({kind: "number", value: 4});
      } else {
        expect(await s.pasteText("Region\tSales\nEast\t10\nWest\t20")).toMatchObject({status: "committed"});
        await s.createSheet("Report"); destination = s.snapshot().activeSheetId;
        expect(await s.execute({kind: "pivot.create", sheetId: destination, name: "Report", anchor: {row: 0, col: 0},
          source: {kind: "range", sheetId: source, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "onSourceChange"},
          definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum"}]},
        })).toMatchObject({status: "committed"});
        const region = s.snapshot().workbook.pivotReports()[0].range; expect(region).not.toBeNull();
        target = {row: Math.min(region!.end.row, region!.start.row + 1), col: region!.start.col};
        expect(s.snapshot().workbook.pivotResultForRange(destination, region!)).not.toBeNull();
        expect(s.snapshot().workbook.cell(destination, target)).toBeDefined();
      }
      s.selectCell(source, {row: 7, col: 7}); expect(s.copySelection()).toMatchObject({status: "copied"}); s.selectCell(destination, target);
      const before = s.snapshot(), exported = s.exportClipboardDocuments(), publications: unknown[] = [];
      const stop = s.subscribe(snapshot => {if (snapshot.workbook !== before.workbook) publications.push(snapshot.workbook);});
      try {expect(await s.execute({kind: "session.insertCopiedCells", shift})).toMatchObject({status: "rejected"});} finally {stop();}
      expect(s.snapshot()).toEqual(before); expect(s.snapshot().workbook).toBe(before.workbook);
      expect(s.snapshot().clipboard).toBe(before.clipboard); expect(s.snapshot().clipboardOverlayVisible).toBe(true);
      expect(s.exportClipboardDocuments()).toEqual(exported); expect(publications).toEqual([]);
    } finally {s.dispose();}
  },
);
