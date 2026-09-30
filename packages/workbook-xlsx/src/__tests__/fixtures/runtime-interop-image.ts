import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {serializeRuntimeXlsxWorkbook} from "../../runtime";

export const INTEROP_IMAGE_DATA = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=";

export async function createInteropImageWorkbook() {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  try {
    const created = await runtime.execute({kind: "image.create", definition: {
      name: "Interop logo", sheetId: "sheet-1", zIndex: 1,
      anchor: {cell: {row: 1, col: 1}, offsetX: 6, offsetY: 8, width: 128, height: 96},
      image: {contentType: "image/png", data: INTEROP_IMAGE_DATA,
        description: "One-pixel interoperability fixture", title: "Interop image"},
    }});
    if (created.status !== "committed") throw Error(JSON.stringify(created));
    const before = runtime.snapshot(), document = before.document();
    const exported = await serializeRuntimeXlsxWorkbook(document);
    if (runtime.snapshot() !== before || JSON.stringify(runtime.snapshot().document()) !== JSON.stringify(document)) throw Error("Export mutated its source");
    return exported;
  } finally {runtime.dispose();}
}
