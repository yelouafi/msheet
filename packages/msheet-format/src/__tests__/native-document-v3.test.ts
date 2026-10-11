import {gzipNativeTestFile, readNativeTestFile} from "./helpers/native-test-file";
import {expect, it} from "vitest";
import {CALCULATION_SEMANTICS_VERSION, createWorkbookRuntime, loadWorkbookRuntime, type WorkbookDocument} from "@msheet/workbook-runtime";
import {decodeNativeDocumentV3, encodeNativeDocumentV3} from "../native-document-v3";
import {RuntimeMsheetFormatAdapter} from "../runtime-msheet-adapter";
import {createRichEncodingWorkbook, RICH_ENCODING_OPTIONS} from "./helpers/rich-encoding-workbook";

function codecDocument() {
  const literals = [
    {value: {kind: "number", value: 1.5}, input: "1.50"},
    {value: {kind: "number", value: 7}, input: "007"},
    {value: {kind: "number", value: 0.5}, input: "50%"},
    {value: "123", input: "'123"},
    {value: {kind: "number", value: 42}, input: "42"},
    {value: true, input: "TRUE"}, {value: false, input: "FALSE"},
    {value: null, input: ""}, {value: "[]", input: "[]"},
    {value: {kind: "error", type: "#NAME?", message: "Unknown function: SUM"}, input: "#NAME?"},
    {value: {kind: "error", type: "#DIV/0!"}, input: "#DIV/0!"},
  ];
  return {
    sheetOrder: ["s"],
    sheets: {s: {cells: literals.map((content, col) => ({row: 0, col,
      data: {content: {kind: "literal", ...content}, format: {bold: true}, futureField: {text: "retain"}}}))}},
    results: {evaluation: {time: 10, randomSeed: 20, calculationSemantics: CALCULATION_SEMANTICS_VERSION}, formulaEvaluations: {s: []}, cells: {s: [
      // The first literal has no result; the next differs in numeric value.
      {row: 0, col: 1, data: {value: {kind: "number", value: 8}}},
      {row: 0, col: 2, data: {value: {kind: "number", value: 0.5}, futureResult: true}},
      {row: 0, col: 8, data: {value: "[]"}},
      {row: 0, col: 9, data: {value: {kind: "error", type: "#NAME?", message: "Different error"}}},
      {row: 0, col: 10, data: {value: {kind: "error", type: "#DIV/0!"}}},
    ]}},
  } as unknown as WorkbookDocument;
}

it("preserves absent, explicit and equal literal results, all StoredValue kinds, sentinel text and every input fallback", () => {
  const document = codecDocument(), wire = encodeNativeDocumentV3(document), decoded = decodeNativeDocumentV3(wire);
  expect(decoded).toEqual(document);
  expect(decoded.sheets.s.cells).toHaveLength(11);
  expect(decoded.results.cells.s).toEqual([
    {row: 0, col: 1, data: {value: {kind: "number", value: 8}}},
    {row: 0, col: 2, data: {futureResult: true, value: {kind: "number", value: 0.5}}},
    {row: 0, col: 8, data: {value: "[]"}},
    {row: 0, col: 9, data: {value: {kind: "error", type: "#NAME?", message: "Different error"}}},
    {row: 0, col: 10, data: {value: {kind: "error", type: "#DIV/0!"}}},
  ]);
  expect((wire.sheets.s as {cells: {inputs: unknown}}).cells.inputs).toEqual([[0, "1.50"], [1, "007"], [2, "50%"], [3, "'123"]]);
  expect(wire.errors).toEqual([{type: "#NAME?", message: "Unknown function: SUM"}, {type: "#DIV/0!"}, {type: "#NAME?", message: "Different error"}]);
});

it("decodes fresh residual objects and payloads for every cell", () => {
  const decoded = decodeNativeDocumentV3(encodeNativeDocumentV3(codecDocument()));
  expect(decoded.sheets.s.cells).toHaveLength(11);
  expect(decoded.sheets.s.cells[0].data.format).toEqual({bold: true});
  expect(decoded.sheets.s.cells[0].data.format).not.toBe(decoded.sheets.s.cells[1].data.format);
  expect(decoded.sheets.s.cells[0].data.content).not.toBe(decoded.sheets.s.cells[1].data.content);
  expect(decoded.results.cells.s[1].data.value).not.toBe((decoded.sheets.s.cells[2].data.content as {value: unknown}).value);
});

it("round-trips the rich S1 oracle exactly in original list order and strictly loads adapter bytes with zero differences", async () => {
  const runtime = await createRichEncodingWorkbook();
  try {
    const document = runtime.snapshot().document();
    const decoded = decodeNativeDocumentV3(encodeNativeDocumentV3(document));
    expect(decoded).toEqual(document);
    expect(decoded.sheets["sheet-1"].cells).toHaveLength(13);
    expect(decoded.results.cells["sheet-1"]).toHaveLength(16);
    expect(decoded.results.formulaEvaluations["sheet-1"]).toHaveLength(5);
    const adapter = new RuntimeMsheetFormatAdapter({...RICH_ENCODING_OPTIONS, resultAgreement: "strict"});
    const exported = await adapter.export(document), imported = await adapter.import(exported.bytes);
    expect(Array.from(exported.bytes.slice(0, 3))).toEqual([0x1f, 0x8b, 0x08]);
    expect(imported.document).toEqual(document);
    expect(imported.diagnostics).toEqual([]);
    const loaded = loadWorkbookRuntime(imported.document, {...RICH_ENCODING_OPTIONS, resultAgreement: "strict"}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {
      expect(loaded.report).toEqual({changedCells: 0, changedFilterRows: 0, changedPivots: 0, droppedClaimCells: 0,
        resourceErrors: 1, samples: [{sheetId: "sheet-1", row: 3, col: 0, reason: "resourceLimit"}], semanticsChanged: false, savedSemantics: 2});
      expect(loaded.runtime.snapshot().document()).toEqual(document);
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot().document()).toEqual(document);
  } finally {runtime.dispose();}
});

it("preserves command-built chunk order in authored, result and evaluation lists", async () => {
  const runtime = createWorkbookRuntime({rows: 4097, cols: 1}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "2"}, {row: 1, col: 0, input: "=A1+1"}, {row: 4096, col: 0, input: "=A2+1"},
    ]})).status).toBe("committed");
    const document = runtime.snapshot().document();
    expect(document.sheets["sheet-1"].cells.map(cell => cell.row)).toEqual([0, 4096, 1]);
    expect(document.results.cells["sheet-1"].map(cell => cell.row)).toEqual([0, 4096, 1]);
    expect(document.results.formulaEvaluations["sheet-1"].map(cell => cell.row)).toEqual([4096, 1]);
    const decoded = decodeNativeDocumentV3(encodeNativeDocumentV3(document));
    expect(decoded.sheets["sheet-1"].cells).toEqual(document.sheets["sheet-1"].cells);
    expect(decoded.results.cells["sheet-1"]).toEqual(document.results.cells["sheet-1"]);
    expect(decoded.results.formulaEvaluations["sheet-1"]).toEqual(document.results.formulaEvaluations["sheet-1"]);
    expect(decoded).toEqual(document);
  } finally {runtime.dispose();}
});

it("preserves full authored numeric precision and input through codec, adapter bytes and strict reload", async () => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "0.30000000000000004"},
    ]})).status).toBe("committed");
    const document = runtime.snapshot().document();
    expect(document.sheets["sheet-1"].cells).toHaveLength(1);
    expect(document.results.cells["sheet-1"]).toHaveLength(1);
    expect(document.results.formulaEvaluations["sheet-1"]).toEqual([]);
    expect(document.sheets["sheet-1"].cells[0].data.content).toEqual({
      kind: "literal", value: {kind: "number", value: 0.30000000000000004}, input: "0.30000000000000004",
      source: {kind: "number", fractionDigits: 17, isPercent: false},
    });
    const decoded = decodeNativeDocumentV3(encodeNativeDocumentV3(document));
    expect(decoded.sheets["sheet-1"].cells[0].data.content).toEqual({
      kind: "literal", value: {kind: "number", value: 0.30000000000000004}, input: "0.30000000000000004",
      source: {kind: "number", fractionDigits: 17, isPercent: false},
    });
    expect(decoded).toEqual(document);
    const adapter = new RuntimeMsheetFormatAdapter({resultAgreement: "strict"});
    const exported = await adapter.export(document);
    const envelope = JSON.parse(await readNativeTestFile(exported.bytes));
    expect(envelope.document.sheets["sheet-1"].cells.values).toEqual([0.30000000000000004]);
    expect(envelope.document.sheets["sheet-1"].cells.inputs).toEqual([]);
    const imported = await adapter.import(exported.bytes);
    expect(imported.document).toEqual(document);
    expect(imported.diagnostics).toEqual([]);
    const loaded = loadWorkbookRuntime(imported.document, {resultAgreement: "strict"}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error(loaded.message);
    try {
      const published = loaded.runtime.snapshot().document();
      expect(published.sheets["sheet-1"].cells[0].data.content).toEqual({
        kind: "literal", value: {kind: "number", value: 0.30000000000000004}, input: "0.30000000000000004",
        source: {kind: "number", fractionDigits: 17, isPercent: false},
      });
      expect(published.results.cells["sheet-1"]).toEqual([{row: 0, col: 0, data: {value: {kind: "number", value: 0.30000000000000004}}}]);
      expect(published).toEqual(document);
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot().document()).toEqual(document);
  } finally {runtime.dispose();}
});

it.each(["codec", "strict", "recompute"] as const)("rejects duplicate sparse input exception indexes through %s with invalid-document", async mode => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "1.50"}]})).status).toBe("committed");
    const document = runtime.snapshot().document(), wire = encodeNativeDocumentV3(document);
    const authored = wire.sheets["sheet-1"] as {cells: {inputs: [number, string][]}};
    expect(authored.cells.inputs).toEqual([[0, "1.50"]]);
    authored.cells.inputs.push([0, "changed"]);
    expect(authored.cells.inputs).toEqual([[0, "1.50"], [0, "changed"]]);
    if (mode === "codec") {
      expect(() => decodeNativeDocumentV3(wire)).toThrowError(expect.objectContaining({code: "invalid-document"}));
    } else {
      const bytes = await gzipNativeTestFile(JSON.stringify({format: "msheet", version: 3, document: wire}));
      await expect(new RuntimeMsheetFormatAdapter({resultAgreement: mode}).import(bytes)).rejects.toMatchObject({code: "invalid-document"});
    }
    expect(runtime.snapshot().document()).toEqual(document);
  } finally {runtime.dispose();}
});

it("preserves an explicit empty-input exception for a nonempty numeric literal", () => {
  const document = {
    sheetOrder: ["s"],
    sheets: {s: {cells: [{row: 0, col: 0, data: {content: {kind: "literal", value: {kind: "number", value: 1.5}, input: ""}}}]}},
    results: {evaluation: {time: 10, randomSeed: 20, calculationSemantics: CALCULATION_SEMANTICS_VERSION}, formulaEvaluations: {s: []},
      cells: {s: [{row: 0, col: 0, data: {value: {kind: "number", value: 1.5}}}]}},
  } as unknown as WorkbookDocument;
  const wire = encodeNativeDocumentV3(document);
  expect((wire.sheets.s as {cells: {inputs: unknown; values: unknown}}).cells.inputs).toEqual([[0, ""]]);
  expect((wire.sheets.s as {cells: {values: unknown}}).cells.values).toEqual([1.5]);
  const decoded = decodeNativeDocumentV3(wire);
  expect(decoded.sheets.s.cells).toEqual([{row: 0, col: 0,
    data: {content: {kind: "literal", value: {kind: "number", value: 1.5}, input: ""}}}]);
  expect(decoded.results.cells.s).toHaveLength(1);
  expect(decoded.results.formulaEvaluations.s).toEqual([]);
  expect(decoded).toEqual(document);
});

it.each(["short authored", "short result", "short evaluations", "intern index", "error index", "pair index", "run overflow", "extra key"])(
  "rejects malformed v3 wire: %s with invalid-document before semantic validation", async scenario => {
    const runtime = await createRichEncodingWorkbook();
    try {
      const wire = encodeNativeDocumentV3(runtime.snapshot().document());
      const authored = wire.sheets["sheet-1"] as {cells: {values: unknown[]; indices: number[]; runs: number[]; extra?: boolean}};
      const results = wire.results.cells["sheet-1"] as {values: unknown[]};
      const evaluations = wire.results.formulaEvaluations["sheet-1"] as {indices: number[]};
      switch (scenario) {
        case "short authored": authored.cells.values.pop(); break;
        case "short result": results.values.pop(); break;
        case "short evaluations": evaluations.indices.pop(); break;
        case "intern index": authored.cells.indices[0] = 999; break;
        case "error index": results.values[0] = [999]; break;
        case "pair index": evaluations.indices[0] = 999; break;
        case "run overflow": authored.cells.runs = [0, Number.MAX_SAFE_INTEGER, authored.cells.values.length]; break;
        case "extra key": authored.cells.extra = true; break;
      }
      expect(() => decodeNativeDocumentV3(wire)).toThrowError(expect.objectContaining({code: "invalid-document"}));
      const bytes = await gzipNativeTestFile(JSON.stringify({format: "msheet", version: 3, document: wire}));
      await expect(new RuntimeMsheetFormatAdapter(RICH_ENCODING_OPTIONS).import(bytes)).rejects.toMatchObject({code: "invalid-document"});
    } finally {runtime.dispose();}
  });

it.each(["missing evaluation", "orphan evaluation", "non-JSON", "cyclic"])("fails loudly on encoder invariant: %s", scenario => {
  const document = codecDocument() as unknown as {sheets: {s: {cells: unknown[]}}; results: {formulaEvaluations: {s: unknown[]}}; extra?: unknown};
  if (scenario === "missing evaluation") document.sheets.s.cells.push({row: 2, col: 0, data: {content: {kind: "formula", formula: "=1"}}});
  if (scenario === "orphan evaluation") document.results.formulaEvaluations.s.push({row: 2, col: 0, data: {time: 1, randomSeed: 2}});
  if (scenario === "non-JSON") document.extra = Infinity;
  if (scenario === "cyclic") document.extra = document;
  expect(() => encodeNativeDocumentV3(document as unknown as WorkbookDocument)).toThrowError(expect.objectContaining({code: "invalid-document"}));
});

it.each(["typical", "all-formula"])("fits the %s 50k command-built cell profile within its byte ceiling", async profile => {
  const runtime = createWorkbookRuntime({rows: 5000, cols: 10}, error => {throw error;});
  try {
    for (let start = 0; start < 5000; start += 1000) {
      const writes = [];
      for (let row = start; row < start + 1000; row++) for (let col = 0; col < 10; col++) {
        const input = profile === "all-formula" ? `=(${row}*10+${col}+1)*2/7`
          : col < 6 ? String(row * 10 + col) : col < 8 ? `Label ${row}` : col === 8 ? `=A${row + 1}*2/7` : `=I${row + 1}+A$1`;
        writes.push({row, col, input});
      }
      expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes})).status).toBe("committed");
    }
    const document = runtime.snapshot().document();
    expect(document.sheets["sheet-1"].cells).toHaveLength(50000);
    expect(document.results.cells["sheet-1"]).toHaveLength(50000);
    expect(document.results.formulaEvaluations["sheet-1"]).toHaveLength(profile === "typical" ? 10000 : 50000);
    expect(decodeNativeDocumentV3(encodeNativeDocumentV3(document))).toEqual(document);
    const adapter = new RuntimeMsheetFormatAdapter({});
    const {bytes} = await adapter.export(document);
    expect(Array.from(bytes.slice(0, 3))).toEqual([0x1f, 0x8b, 0x08]);
    expect((await adapter.import(bytes)).document).toEqual(document);
    const jsonBytes = new TextEncoder().encode(await readNativeTestFile(bytes)).byteLength;
    console.log(`${profile}: gzip ${bytes.byteLength} bytes (${bytes.byteLength / 50000} B/cell), JSON ${jsonBytes} bytes (${jsonBytes / 50000} B/cell)`);
    expect(jsonBytes).toBeLessThanOrEqual(50000 * (profile === "typical" ? 32 : 56));
    expect(bytes.byteLength).toBeLessThanOrEqual(50000 * (profile === "typical" ? 6 : 9.5));
  } finally {runtime.dispose();}
}, 120000);

it.each(["strict", "recompute"] as const)("rejects a native v3 file without its required stamp through %s with invalid-document", async resultAgreement => {
  const runtime = createWorkbookRuntime({}, error => {throw error;});
  try {
    const envelope = JSON.parse(JSON.stringify({format: "msheet", version: 3, document: encodeNativeDocumentV3(runtime.snapshot().document())}));
    const evaluation = envelope.document.results.evaluation as {calculationSemantics?: number};
    delete evaluation.calculationSemantics;
    const bytes = await gzipNativeTestFile(JSON.stringify(envelope));
    await expect(new RuntimeMsheetFormatAdapter({resultAgreement}).import(bytes)).rejects.toMatchObject({
      code: "invalid-document", message: "Invalid document calculation semantics stamp.",
    });
  } finally {runtime.dispose();}
});
