import { SpreadsheetEngine } from "../SpreadsheetEngine";

const ITERATIONS = 2_000_000;
const RUNS = 7;
const engine = new SpreadsheetEngine({ persistence: null, rows: 100, cols: 100 });
const sheetId = engine.getState().sheetOrder[0]!;
for (let row = 0; row < 16; row += 1) {
  for (let col = 0; col < 16; col += 1) {
    engine.setCellInput(sheetId, row, col, String(row * 16 + col));
  }
}

type NumericCell = {
  readonly value: { readonly kind: "number"; readonly value: number };
};
const readViews: NumericCell[] = [];
const snapshots: NumericCell[] = [];
for (let row = 0; row < 16; row += 1) {
  for (let col = 0; col < 16; col += 1) {
    readViews.push(engine.getCellData(sheetId, row, col)! as NumericCell);
    snapshots.push(engine.createCellSnapshot(sheetId, row, col)! as NumericCell);
  }
}
let sink = 0;

function measure(label: string, read: (count: number) => void) {
  for (let index = 0; index < 3; index += 1) read(100_000);
  const samples: number[] = [];
  for (let index = 0; index < RUNS; index += 1) {
    const start = performance.now();
    read(ITERATIONS);
    samples.push(performance.now() - start);
  }
  samples.sort((left, right) => left - right);
  const medianMs = samples[Math.floor(samples.length / 2)]!;
  return {
    label,
    medianMs: Number(medianMs.toFixed(2)),
    minMs: Number(samples[0]!.toFixed(2)),
    nsPerOperation: Number((medianMs * 1_000_000 / ITERATIONS).toFixed(1)),
  };
}

const ownedSnapshot = measure("owned snapshot nested read", (count) => {
  for (let index = 0; index < count; index += 1) {
    sink += snapshots[index & 255]!.value.value;
  }
});
const retainedReadView = measure("retained read view nested read", (count) => {
  for (let index = 0; index < count; index += 1) {
    sink += readViews[index & 255]!.value.value;
  }
});
const getCellDataRead = measure("getCellData plus nested read", (count) => {
  for (let index = 0; index < count; index += 1) {
    const row = (index >> 4) & 15;
    const col = index & 15;
    sink += (engine.getCellData(sheetId, row, col)! as NumericCell).value.value;
  }
});

console.log(JSON.stringify({
  iterations: ITERATIONS,
  runs: RUNS,
  ownedSnapshot,
  retainedReadView,
  getCellDataRead,
  ratios: {
    retainedReadViewVsSnapshot: Number(
      (retainedReadView.medianMs / ownedSnapshot.medianMs).toFixed(2),
    ),
    getCellDataVsSnapshot: Number(
      (getCellDataRead.medianMs / ownedSnapshot.medianMs).toFixed(2),
    ),
  },
  sink,
}, null, 2));
