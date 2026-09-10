import {expectTypeOf, it} from "vitest";
import type {PersistedSpreadsheetPivotTableV6, WorkbookDocument} from "@msheet/workbook";
import type {WorkbookFormatAdapter} from "@msheet/workbook-io";
import {
  parseXlsxWorkbook, serializeXlsxWorkbook, WorkbookXlsxAdapter,
  type XlsxBridgeDocument, type XlsxBridgePivotTableV6, type WorkbookXlsxDiagnostic,
} from "../index";

it("preserves the historical XLSX adapter contract independently of the engine", () => {
  expectTypeOf<XlsxBridgeDocument>().toEqualTypeOf<WorkbookDocument>();
  expectTypeOf<XlsxBridgePivotTableV6>().toEqualTypeOf<PersistedSpreadsheetPivotTableV6>();
  expectTypeOf<Awaited<ReturnType<typeof parseXlsxWorkbook>>["document"]>().toEqualTypeOf<WorkbookDocument>();
  expectTypeOf<Awaited<ReturnType<typeof parseXlsxWorkbook>>["state"]>().toEqualTypeOf<WorkbookDocument>();
  expectTypeOf<Parameters<typeof serializeXlsxWorkbook>[0]>().toEqualTypeOf<WorkbookDocument>();
  expectTypeOf<WorkbookXlsxAdapter>().toExtend<WorkbookFormatAdapter<WorkbookDocument, WorkbookXlsxDiagnostic>>();
});
