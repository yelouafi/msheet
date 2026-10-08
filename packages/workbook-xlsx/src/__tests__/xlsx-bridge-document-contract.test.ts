import {expectTypeOf, it} from "vitest";
import type {WorkbookFormatAdapter} from "@msheet/workbook-io";
import type {WorkbookSnapshot} from "@msheet/workbook-runtime";
import type {PersistedPivotDefinitionV6} from "@msheet/pivot";
import {
  parseXlsxWorkbook, serializeXlsxWorkbook, WorkbookXlsxAdapter,
  type XlsxBridgeDocument, type XlsxBridgePivotTableV6, type WorkbookXlsxDiagnostic,
} from "../index";
import {RuntimeWorkbookXlsxAdapter, parseRuntimeXlsxWorkbook, serializeRuntimeXlsxWorkbook} from "@msheet/workbook-xlsx/runtime";

type RuntimeDocument = ReturnType<WorkbookSnapshot["document"]>;

it("keeps the internal codec and compatibility adapter on the bridge document", () => {
  expectTypeOf<XlsxBridgePivotTableV6["definition"]>().toEqualTypeOf<PersistedPivotDefinitionV6>();
  expectTypeOf<Awaited<ReturnType<typeof parseXlsxWorkbook>>["document"]>().toEqualTypeOf<XlsxBridgeDocument>();
  expectTypeOf<Awaited<ReturnType<typeof parseXlsxWorkbook>>["state"]>().toEqualTypeOf<XlsxBridgeDocument>();
  expectTypeOf<Parameters<typeof serializeXlsxWorkbook>[0]>().toEqualTypeOf<XlsxBridgeDocument>();
  expectTypeOf<WorkbookXlsxAdapter>().toExtend<WorkbookFormatAdapter<XlsxBridgeDocument, WorkbookXlsxDiagnostic>>();
});

it("uses the current canonical snapshot document at the public runtime adapter boundary", () => {
  expectTypeOf<Awaited<ReturnType<typeof parseRuntimeXlsxWorkbook>>["document"]>().toEqualTypeOf<RuntimeDocument>();
  expectTypeOf<Parameters<typeof serializeRuntimeXlsxWorkbook>[0]>().toEqualTypeOf<RuntimeDocument>();
  expectTypeOf<RuntimeWorkbookXlsxAdapter>().toExtend<WorkbookFormatAdapter<RuntimeDocument, WorkbookXlsxDiagnostic>>();
  expectTypeOf<Awaited<ReturnType<RuntimeWorkbookXlsxAdapter["import"]>>["document"]>().toEqualTypeOf<RuntimeDocument>();
  expectTypeOf<Parameters<RuntimeWorkbookXlsxAdapter["export"]>[0]>().toEqualTypeOf<RuntimeDocument>();
});
