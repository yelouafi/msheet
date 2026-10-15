import {existingCorpusFile, readCorpusFile, writeCorpusFile, regeneratingCorpus} from "./helpers/corpus-files.mjs";
import {decodeNativeDocumentV5} from "../native-document-v5";
import {afterEach, beforeEach, describe, expect, it, vi} from "vitest";
import {CALCULATION_SEMANTICS_VERSION, loadWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
import {gzipNativeTestFile, readNativeTestFile} from "./helpers/native-test-file";
import {corpusJson, projectCorpus, type CorpusProjection} from "./helpers/corpus-projection";
import {CORPUS_WORKBOOKS} from "./helpers/corpus-workbooks";
import {planCorpusRegeneration, type CorpusCandidate} from "./helpers/corpus-regeneration";

const projectedCellCounts: Readonly<Record<string, Readonly<Record<string, number>>>> = {
  rich: {"sheet-1": 16, "sheet-2": 4}, "literals-errors": {"sheet-1": 18},
  "refs-names-tables": {"sheet-1": 10, "sheet-2": 3, "sheet-3": 7}, "spills-cycles": {"sheet-1": 40},
  "volatile-limits": {"sheet-1": 13}, "filters-cf": {"sheet-1": 25, "sheet-2": 1, "sheet-3": 3},
  pivots: {"sheet-1": 19, "sheet-2": 12, "sheet-3": 4}, "structural-history": {"sheet-1": 4, "sheet-2": 4},
};

beforeEach(() => vi.stubEnv("TZ", "UTC"));
afterEach(() => vi.unstubAllEnvs());
if (regeneratingCorpus) {
  it("regenerates the complete corpus only after all stamp refusal rules pass", async () => {
    const candidates: CorpusCandidate[] = [];
    for (const workbook of CORPUS_WORKBOOKS) {
      const {runtime, intents} = await workbook.create();
      try {
        const adapter = new RuntimeMsheetFormatAdapter(workbook.options);
        candidates.push({name: workbook.name,
          native: corpusJson(JSON.parse(await readNativeTestFile((await adapter.export(runtime.snapshot().document())).bytes))),
          results: projectCorpus(runtime.snapshot(), workbook.options, intents),
          previousNative: await existingCorpusFile(workbook.name, "msheet"), previousResults: await existingCorpusFile(workbook.name, "results")});
      } finally {runtime.dispose();}
    }
    const writes = planCorpusRegeneration(candidates);
    for (const write of writes) {
      if (write.native !== undefined) await writeCorpusFile(write.name, "msheet", write.native);
      if (write.results !== undefined) await writeCorpusFile(write.name, "results", write.results);
    }
    expect(candidates.map(candidate => candidate.name)).toEqual(["rich", "literals-errors", "refs-names-tables", "spills-cycles", "volatile-limits", "filters-cf", "pivots", "structural-history"]);
  });
} else {
  describe.each(CORPUS_WORKBOOKS)("golden corpus $name", workbook => {
    it("R1 forbids dormant intents by matching every key to a projected address", async () => {
      const {runtime, intents} = await workbook.create();
      try {
        const projection = projectCorpus(runtime.snapshot(), workbook.options, intents);
        const counts = projectedCellCounts[workbook.name];
        expect(Object.keys(projection.sheets).sort()).toEqual(Object.keys(counts).sort());
        expect(Object.keys(intents).sort()).toEqual(Object.keys(counts).sort());
        for (const [sheetId, count] of Object.entries(counts)) {
          const addresses = Object.keys(projection.sheets[sheetId].cells).sort();
          expect(addresses).toHaveLength(count);
          expect(Object.keys(intents[sheetId]).sort()).toEqual(addresses);
        }
      } finally {runtime.dispose();}
    });
    it("(a) recomputes with the exact zero report and also imports strictly", async () => {
      const bytes = await gzipNativeTestFile(await readCorpusFile(workbook.name, "msheet"));
      // Decode for the report without the adapter's recomputation erasing disagreements.
      const envelope = JSON.parse(await readCorpusFile(workbook.name, "msheet"));
      const loaded = loadWorkbookRuntime(decodeNativeDocumentV5(envelope.document), {...workbook.options, resultAgreement: "recompute"}, error => {throw error;});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw new Error(loaded.message);
      try {
        expect(loaded.report).toEqual({resultsCompared: false, changedCells: 0, changedFilterRows: 0, changedPivots: 0, droppedClaimCells: 0,
          resourceErrors: workbook.resourceErrors, samples: workbook.resourceSamples,
          semanticsChanged: false, savedSemantics: CALCULATION_SEMANTICS_VERSION});
        expect((await new RuntimeMsheetFormatAdapter({...workbook.options, resultAgreement: "strict"}).import(bytes)).diagnostics).toEqual([]);
      } finally {loaded.runtime.dispose();}
    });
    it("(b) exports the loaded native envelope byte-for-byte as canonical JSON", async () => {
      const native = await readCorpusFile(workbook.name, "msheet");
      const adapter = new RuntimeMsheetFormatAdapter({...workbook.options, resultAgreement: "strict"});
      const imported = await adapter.import(await gzipNativeTestFile(native));
      const loaded = loadWorkbookRuntime(imported.document, {...workbook.options, resultAgreement: "strict"}, error => {throw error;});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw new Error(loaded.message);
      try {
        const exported = await adapter.export(loaded.runtime.snapshot().document());
        expect(exported.diagnostics).toEqual([]);
        expect(corpusJson(JSON.parse(await readNativeTestFile(exported.bytes)))).toBe(native);
      } finally {loaded.runtime.dispose();}
    });
    it("(c) projects public reads to the readable results", async () => {
      const adapter = new RuntimeMsheetFormatAdapter({...workbook.options, resultAgreement: "strict"});
      const imported = await adapter.import(await gzipNativeTestFile(await readCorpusFile(workbook.name, "msheet")));
      const loaded = loadWorkbookRuntime(imported.document, workbook.options, error => {throw error;});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw new Error(loaded.message);
      const generated = await workbook.create();
      try {
        const results = JSON.parse(await readCorpusFile(workbook.name, "results"));
        expect(projectCorpus(loaded.runtime.snapshot(), workbook.options, generated.intents)).toEqual(results);
      } finally {loaded.runtime.dispose(); generated.runtime.dispose();}
    });
    it("(d) carries the current calculation stamp in results", async () => {
      const results = JSON.parse(await readCorpusFile(workbook.name, "results")) as CorpusProjection;
      expect(results.calculationSemantics).toBe(CALCULATION_SEMANTICS_VERSION);
    });
    it("(e) reproduces the committed projection and native envelope through ordinary commands", async () => {
      const {runtime, intents} = await workbook.create();
      try {
        const results = JSON.parse(await readCorpusFile(workbook.name, "results"));
        expect(projectCorpus(runtime.snapshot(), workbook.options, intents)).toEqual(results);
        const exported = await new RuntimeMsheetFormatAdapter(workbook.options).export(runtime.snapshot().document());
        expect(corpusJson(JSON.parse(await readNativeTestFile(exported.bytes)))).toBe(await readCorpusFile(workbook.name, "msheet"));
      } finally {runtime.dispose();}
    });
  });
}
