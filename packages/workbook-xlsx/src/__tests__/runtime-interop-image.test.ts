import {expect, it, vi} from "vitest";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {parseRuntimeXlsxWorkbook} from "../runtime";
import {parseXlsxWorkbook} from "../index";
import {createInteropImageWorkbook, INTEROP_IMAGE_DATA} from "./fixtures/runtime-interop-image";
vi.mock("@msheet/workbook", () => {throw Error("Image fixture must use current runtime commands.");});
it("preserves the external image fixture's exact bytes, metadata and anchor through strict reload", async () => {
  const exported = await createInteropImageWorkbook(), parsed = await parseXlsxWorkbook(exported.bytes);
  expect(exported.warnings).toEqual([]); expect(parsed.warnings).toEqual([]);
  expect(Object.values(parsed.document.sheetObjects!)).toEqual([expect.objectContaining({
    kind: "image", name: "Interop logo", sheetId: "sheet-1", zIndex: 1,
    anchor: {cell: {row: 1, col: 1}, offsetX: 6, offsetY: 8, width: 128, height: 96},
    image: {contentType: "image/png", data: INTEROP_IMAGE_DATA, description: "One-pixel interoperability fixture", title: "Interop image"},
  })]);
  const imported = await parseRuntimeXlsxWorkbook(exported.bytes, {}, {time: 1000, randomSeed: 42});
  expect(imported.warnings).toEqual([]);
  const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().document()).toEqual(imported.document);}
  finally {loaded.runtime.dispose();}
});
