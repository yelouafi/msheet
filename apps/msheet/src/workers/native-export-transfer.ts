import type {RuntimeWorkbookDocument} from "@msheet/msheet-format/runtime";

type Target = {sheetId: string; kind: "authored" | "calculated" | "evaluation"; length: number};
export type NativeExportRequest = {id: number; document: RuntimeWorkbookDocument; kind?: undefined}
  | {id: number; kind: "begin"; document: RuntimeWorkbookDocument; targets: Target[]}
  | {id: number; kind: "append"; target: number; offset: number; records: readonly unknown[]}
  | {id: number; kind: "finish"};
const CHUNK_SIZE = 256;

/** Keep sparse cell vectors out of a single blocking structured clone. Other
 * document metadata is preserved verbatim and still validated by the worker. */
export function* planNativeExportTransfer(id: number, document: RuntimeWorkbookDocument): Generator<NativeExportRequest> {
  const targets: Target[] = [], arrays: (readonly unknown[])[] = [];
  const capture = (sheetId: string, kind: Target["kind"], records: readonly unknown[]) => {
    targets.push({sheetId, kind, length: records.length}); arrays.push(records);
    return [];
  };
  const sheets = Object.fromEntries(Object.entries(document.sheets).map(([sheetId, sheet]) =>
    [sheetId, {...sheet, cells: capture(sheetId, "authored", sheet.cells)}]));
  const cells = Object.fromEntries(Object.entries(document.results.cells).map(([sheetId, records]) =>
    [sheetId, capture(sheetId, "calculated", records)]));
  const formulaEvaluations = Object.fromEntries(Object.entries(document.results.formulaEvaluations).map(([sheetId, records]) =>
    [sheetId, capture(sheetId, "evaluation", records)]));
  if (arrays.reduce((sum, records) => sum + records.length, 0) <= CHUNK_SIZE) {yield {id, document}; return;}
  yield {id, kind: "begin", document: {...document, sheets, results: {...document.results, cells, formulaEvaluations}}, targets};
  for (let target = 0; target < arrays.length; target++) {
    const records = arrays[target]!;
    for (let offset = 0; offset < records.length; offset += CHUNK_SIZE)
      yield {id, kind: "append", target, offset, records: records.slice(offset, offset + CHUNK_SIZE)};
  }
  yield {id, kind: "finish"};
}

/** Each worker-owned assembly is detached by structured clone. Never pass a
 * partial document to semantic validation or retain a rejected assembly. */
export function createNativeExportAssembler() {
  const pending = new Map<number, {document: RuntimeWorkbookDocument; targets: {records: unknown[]; length: number}[]}>();
  return (request: NativeExportRequest): RuntimeWorkbookDocument | undefined => {
    const {id} = request;
    try {
      if (!Number.isSafeInteger(id) || id < 1) throw Error("Invalid native export request id.");
      if (request.kind === undefined) {
        if (pending.has(id)) throw Error("Duplicate native export request.");
        return request.document;
      }
      if (request.kind === "begin") {
        if (pending.has(id)) throw Error("Duplicate native export request.");
        const seen = new Set<unknown>();
        const targets = request.targets.map(target => {
          const {sheetId, kind, length} = target;
          const records = kind === "authored" ? Object.getOwnPropertyDescriptor(request.document.sheets, sheetId)?.value?.cells
            : kind === "calculated" ? Object.getOwnPropertyDescriptor(request.document.results.cells, sheetId)?.value
            : kind === "evaluation" ? Object.getOwnPropertyDescriptor(request.document.results.formulaEvaluations, sheetId)?.value : undefined;
          if (!Array.isArray(records) || records.length || seen.has(records) || !Number.isSafeInteger(length) || length < 0)
            throw Error("Invalid native export transfer target.");
          seen.add(records); return {records, length};
        });
        pending.set(id, {document: request.document, targets}); return;
      }
      const assembly = pending.get(id);
      if (!assembly) throw Error("Missing native export transfer.");
      if (request.kind === "append") {
        const target = assembly.targets[request.target];
        if (!Number.isSafeInteger(request.target) || !target || request.offset !== target.records.length
          || !Array.isArray(request.records) || request.records.length < 1 || request.records.length > CHUNK_SIZE
          || target.records.length + request.records.length > target.length) throw Error("Invalid native export transfer chunk.");
        target.records.push(...request.records); return;
      }
      if (request.kind !== "finish" || assembly.targets.some(target => target.records.length !== target.length))
        throw Error("Incomplete native export transfer.");
      pending.delete(id); return assembly.document;
    } catch (error) {pending.delete(id); throw error;}
  };
}
