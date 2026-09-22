import {expect, it} from "vitest";
import {createWorkbookRuntime} from "@msheet/workbook-runtime";
import {RuntimeMsheetFormatAdapter} from "@msheet/msheet-format/runtime";
import {createNativeExportAssembler, planNativeExportTransfer, type NativeExportRequest} from "../native-export-transfer";

async function fixture() {
  const runtime = createWorkbookRuntime({rows: 600, cols: 2}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 600}, (_, row) => ({row, col: 0, input: String(row)}))});
  const document = runtime.snapshot().document(); runtime.dispose();
  return {document, messages: [...planNativeExportTransfer(1, document)]};
}
it("assembles bounded cloned vectors without publishing a partial document and exports exact native data", async () => {
  const {document, messages} = await fixture(), assemble = createNativeExportAssembler();
  expect(messages[0].kind).toBe("begin"); expect(messages.at(-1)?.kind).toBe("finish");
  let restored;
  for (const message of messages) {
    if (message.kind === "append") expect(message.records.length).toBeLessThanOrEqual(256);
    restored = assemble(structuredClone(message));
    if (message.kind !== "finish") expect(restored).toBeUndefined();
  }
  expect(restored).toEqual(document);
  expect(Object.isFrozen(document.sheets["sheet-1"].cells)).toBe(true);
  const adapter = new RuntimeMsheetFormatAdapter({});
  const bytes = (await adapter.export(restored!)).bytes;
  expect((await adapter.import(bytes)).document).toEqual(document);
});
it.each(["missing", "repeat", "offset", "target", "length"])("rejects %s chunks, drops the assembly and permits a clean retry", async failure => {
  const {messages} = await fixture(), assemble = createNativeExportAssembler();
  const cloned = () => messages.map(message => structuredClone(message));
  const [begin, chunk] = cloned();
  assemble(begin!);
  if (chunk?.kind !== "append") throw Error("Expected chunk");
  if (failure === "repeat") assemble(chunk);
  const invalid: NativeExportRequest = failure === "missing" ? {id: 1, kind: "finish"}
    : failure === "offset" ? {...chunk, offset: 1}
    : failure === "target" ? {...chunk, target: -1}
    : failure === "length" ? {...chunk, records: Array(257).fill(null)} : chunk;
  expect(() => assemble(invalid)).toThrow();
  expect(() => assemble({id: 1, kind: "finish"})).toThrow("Missing");
  let restored;
  for (const message of cloned()) restored = assemble(message);
  expect(restored).toBeDefined();
});
it("keeps overlapping assemblies independent and rejects duplicate starts", async () => {
  const {document, messages} = await fixture(), assemble = createNativeExportAssembler();
  assemble(structuredClone(messages[0]!));
  const second = [...planNativeExportTransfer(2, document)];
  assemble(structuredClone(second[0]!));
  expect(() => assemble(structuredClone(messages[0]!))).toThrow("Duplicate");
  let restored;
  for (const message of second.slice(1)) restored = assemble(structuredClone(message));
  expect(restored).toEqual(document);
});

it("does not treat successful transfer as semantic document validation", async () => {
  const {messages} = await fixture(), assemble = createNativeExportAssembler();
  let restored;
  let altered = false;
  for (const original of messages) {
    const message = structuredClone(original);
    if (!altered && message.kind === "append") {
      (message.records[0] as {row: number}).row = -1; altered = true;
    }
    restored = assemble(message);
  }
  expect(restored).toBeDefined();
  await expect(new RuntimeMsheetFormatAdapter({}).export(restored!)).rejects.toThrow("outside");
});
