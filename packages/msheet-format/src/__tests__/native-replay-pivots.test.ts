import {expect, it} from "vitest";
import {encodeNativeDocumentV5} from "../native-document-v5";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
import {createRichEncodingWorkbook, RICH_ENCODING_OPTIONS} from "./helpers/rich-encoding-workbook";
import {gzipNativeTestFile} from "./helpers/native-test-file";

it.each(["result", "fields", "sourceMembers", "layout", "definition", "revision", "snapshot", "definitionSnapshot", "locale", "missing", "orphan"])(
  "rejects removed Pivot payloads and malformed retained inputs: %s", async scenario => {
    const source = await createRichEncodingWorkbook();
    try {
      const wire = encodeNativeDocumentV5(source.snapshot().document()) as any;
      expect(Object.keys(wire.results.pivots)).toEqual(["pivot-1"]);
      const pivot = wire.results.pivots["pivot-1"];
      expect(Object.keys(pivot).sort()).toEqual(["definitionSnapshot", "locale", "resultRevision", "sourceRevision", "sourceSnapshot"]);
      if (["result", "fields", "sourceMembers", "layout", "definition"].includes(scenario)) pivot[scenario] = {};
      if (scenario === "revision") pivot.resultRevision = 0;
      if (scenario === "snapshot") pivot.sourceSnapshot.source.id = "missing-source";
      if (scenario === "definitionSnapshot") pivot.definitionSnapshot.unknown = true;
      if (scenario === "locale") pivot.locale = "not_a_locale";
      if (scenario === "missing") delete wire.results.pivots["pivot-1"];
      if (scenario === "orphan") wire.results.pivots.extra = pivot;
      const bytes = await gzipNativeTestFile(JSON.stringify({format: "msheet", version: 5, document: wire}));
      await expect(new RuntimeMsheetFormatAdapter(RICH_ENCODING_OPTIONS).prepareImport(bytes)).rejects.toMatchObject({code: "invalid-document"});
      expect(source.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 1.5});
    } finally {source.dispose();}
  });
