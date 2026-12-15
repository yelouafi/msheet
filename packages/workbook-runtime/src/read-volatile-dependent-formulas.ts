import {LocationCodec} from "./internal/location-codec";
import {createDirtyFormulaSelection} from "./features/dirty-formulas";
import {ownData, type Immutable} from "./internal/owned-data";
import type {WorkbookState} from "./model/workbook";

export function readVolatileDependentFormulas(state: Immutable<WorkbookState>) {
  const locations = new LocationCodec(Object.keys(state.document.sheets));
  const selection = createDirtyFormulaSelection({...state.calculation, locations, sheetName: id => state.document.sheets[id].name});
  const order = new Map(state.document.sheetOrder.map((id, index) => [id, index]));
  return ownData([...selection.dirty].map(key => locations.location(key))
    .sort((a, b) => order.get(a.sheetId)! - order.get(b.sheetId)! || a.row - b.row || a.col - b.col));
}
