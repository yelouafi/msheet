import {PackedCellCodec} from "../internal/packed-cell-codec";
import type {AuthoredCell, CalculatedCell} from "../model/workbook";
import {planMapStoredCells, type CellStore} from "../internal/cell-store";
import {ownData} from "../internal/owned-data";
const contentKindPath = ownData(["content", "kind"]);

/** Initial literal projection maps storage through its payload capability. */
export function* planInitialLiteralProjection(cells: CellStore<AuthoredCell>): Generator<void, CellStore<CalculatedCell>> {
  const values = new WeakMap<object, CalculatedCell>();
  return yield* planMapStoredCells<AuthoredCell, CalculatedCell>(cells, cell => {
    const content = cell.content;
    if (content.kind !== "literal") throw new Error("Literal projection requires literal authored cells.");
    let value = values.get(content);
    if (!value) {value = ownData({value: content.value}); values.set(content, value);}
    return value;
  }, new PackedCellCodec<CalculatedCell>(), {fields: [{key: "value", path: ["content", "value"]}], accepts: read => read(contentKindPath) === "literal"});
}
