import {writeHeapSnapshot} from "node:v8";
import {readFileSync, mkdirSync, writeFileSync} from "node:fs";
import {resolve} from "node:path";
import {buildOpenFixture} from "./open-fixture";
import {summarizeHeap, type V8Snapshot} from "./heap-summary";

const output = resolve(process.argv[2] ?? ".tmp/heap-breakdown");
mkdirSync(output, {recursive: true});
const host = globalThis as typeof globalThis & {gc?: () => void; __heapWorkbook?: Awaited<ReturnType<typeof buildOpenFixture>>};
if (!host.gc) throw Error("Run Node with --expose-gc");
host.gc(); const baseline = process.memoryUsage().heapUsed;
host.__heapWorkbook = await buildOpenFixture(10_000, "typical");
host.gc(); const heapUsed = process.memoryUsage().heapUsed;
const file = writeHeapSnapshot(resolve(output, "typical-100k.heapsnapshot"));
const summary = summarizeHeap(JSON.parse(readFileSync(file, "utf8")) as V8Snapshot);
const result = {node: process.version, cells: 100_000, profile: "6 numbers / 2 texts / 2 formulas; live runtime after five 20k public-command batches",
  baselineHeapBytes: baseline, heapUsedBytes: heapUsed, incrementalHeapBytes: heapUsed - baseline,
  bytesPerCell: (heapUsed - baseline) / 100_000, snapshot: file, ...summary};
writeFileSync(resolve(output, "summary.json"), JSON.stringify(result, null, 2));
console.log(JSON.stringify({...result, top: undefined}, null, 2));
console.table(summary.top.map(({shape, count, selfBytes, retainedBytes, largestRetainerBytes}) => ({shape, count, selfBytes, retainedBytes, largestRetainerBytes})));
host.__heapWorkbook.dispose(); delete host.__heapWorkbook;
