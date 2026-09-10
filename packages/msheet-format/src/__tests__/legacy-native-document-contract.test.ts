import {expect, expectTypeOf, it} from "vitest";
import type {WorkbookDocument} from "@msheet/workbook";
import {createRichWorkbook} from "./rich-workbook.fixture";
import {NATIVE_WORKBOOK_FORMAT, parseNativeWorkbook, readMsheet, writeMsheet, type NativeWorkbookDocumentV1} from "../index";

it("retains the complete historical document contract without a production engine dependency", () => {
  expectTypeOf<NativeWorkbookDocumentV1>().toEqualTypeOf<WorkbookDocument>();
  expectTypeOf<ReturnType<typeof readMsheet>>().toEqualTypeOf<WorkbookDocument>();
  const original = createRichWorkbook().createWorkbookDocument();
  const source: NativeWorkbookDocumentV1 = original;
  expect(readMsheet(writeMsheet(source))).toEqual(original);
  const migrated = parseNativeWorkbook(JSON.stringify({format: NATIVE_WORKBOOK_FORMAT, version: 0, workbook: source}));
  expect(migrated.migratedFromVersion).toBe(0);
  expect(migrated.document).toEqual(original);
});
