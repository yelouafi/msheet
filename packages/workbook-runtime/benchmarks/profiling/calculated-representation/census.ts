import {cellDirectory, type CellBlock} from "../../../src/internal/cell-store-root";
import {blockSize, consumeBlockPayload, hasBlockOffset} from "../../../src/internal/cell-store-block";
import type {CellStore} from "../../../src/internal/cell-store";
import {numericEntriesInRange, type NumericTree} from "../../../src/internal/numeric-tree";
import type {CalculatedCell} from "../../../src/model/workbook";

/** Count only calculated-cell blocks, independent of diagnostic hooks. */
export function calculatedCensus(cells: CellStore<CalculatedCell>) {
  const result = {packedBlocks: 0, referenceBlocks: 0, otherBlocks: 0,
    packedSlots: 0, referenceSlots: 0, otherSlots: 0};
  for (const [, bands] of numericEntriesInRange(cellDirectory(cells), 0, Number.MAX_SAFE_INTEGER))
    for (const [, block] of numericEntriesInRange<CellBlock<CalculatedCell>>(
      bands as NumericTree<CellBlock<CalculatedCell>>, 0, Number.MAX_SAFE_INTEGER)) {
      const slots = blockSize(block);
      if (block.values || Object.hasOwn(block, "single")) {
        result.referenceBlocks++; result.referenceSlots += slots; continue;
      }
      let first = 0;
      while (!hasBlockOffset(block, first)) first++;
      const packed = consumeBlockPayload(block, first, payload => !!payload.packedGraph);
      if (packed) {result.packedBlocks++; result.packedSlots += slots;}
      else {result.otherBlocks++; result.otherSlots += slots;}
    }
  return result;
}

export function assertRepresentation(census: ReturnType<typeof calculatedCensus>, mode: "packed" | "reference",
  requireDense = true): void {
  if (census.otherBlocks) throw Error(`Unknown calculated payload: ${JSON.stringify(census)}`);
  if (mode === "reference" && census.packedBlocks) throw Error(`Reference variant inherited packed calculated cells: ${JSON.stringify(census)}`);
  if (mode === "packed" && requireDense && !census.packedBlocks) throw Error(`Packed variant never built a packed calculated block: ${JSON.stringify(census)}`);
}
