import {expect, it} from "vitest";
import {createOoxmlPackage, writeOoxmlArchive, readOoxmlArchive} from "@msheet/ooxml";
import {encodeXlsxCoreWorkbook} from "@msheet/xlsx";
import {loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";
it.each([["", true], [' showZeros="0"', false], [' showZeros="false"', false], [' showZeros="1"', true]] as const)(
  "round-trips sheetView%s through native import and XLSX export", async (attribute, expected) => {
    const pkg = encodeXlsxCoreWorkbook({dateSystem: "1900", calculationMode: "automatic", fullCalculationOnLoad: true,
      styles: [{}], sheets: [{name: "Zeros", visibility: "visible", showGridlines: true, frozenRows: 0, frozenColumns: 0,
        columns: [], rows: [], cells: [], merges: []}]}), parts = new Map(pkg.parts);
    const xml = new TextDecoder().decode(parts.get("xl/worksheets/sheet1.xml"));
    parts.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(xml.replace('<sheetView ', `<sheetView${attribute} `)));
    const adapter = new RuntimeWorkbookXlsxAdapter(), imported = await adapter.import(await writeOoxmlArchive(createOoxmlPackage(parts)));
    expect(imported.document.sheetOrder).toEqual(["sheet-1"]);
    expect(imported.document.sheets["sheet-1"]).toMatchObject({showZeros: expected});
    expect(imported.diagnostics).toEqual([]);
    const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().sheet("sheet-1")).toMatchObject({showZeros: expected});
      const exported = await adapter.export(loaded.runtime.snapshot().document());
      expect(exported.diagnostics).toEqual([]);
      const archive = await readOoxmlArchive(exported.bytes);
      const exportedXml = new TextDecoder().decode(archive.parts.get("xl/worksheets/sheet1.xml"));
      if (!expected) expect(exportedXml).toContain('showZeros="0"');
      else expect(exportedXml).not.toContain("showZeros");
      const reopened = await adapter.import(exported.bytes);
      expect(reopened.document.sheetOrder).toEqual(["sheet-1"]);
      expect(reopened.document.sheets["sheet-1"]).toMatchObject({showZeros: expected});
      expect(reopened.diagnostics).toEqual([]);
    } finally {loaded.runtime.dispose();}
  });
