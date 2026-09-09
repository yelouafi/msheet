import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookNamedRangeManagerReadModel} from "../workbook-named-range-manager";

it("shows malformed extension results as name errors and permits repair with undo", async () => {
  const sheetId = "sheet-1", cell = {row: 0, col: 0};
  const session = createWorkbookSession({formulaFunctionPacks: [{functions: [
    {id: "badscalar", canonicalName: "BADSCALAR", category: "test", impl: () => ({hostile: true}) as never},
    {id: "badarray", canonicalName: "BADARRAY", category: "test", impl: () => ({kind: "array", height: 1, width: 0, values: [[]]})},
    {id: "badundefined", canonicalName: "BADUNDEFINED", category: "test", impl: () => undefined as never},
  ]}]}, () => {});
  try {
    for (const [name, refersTo] of [["BrokenScalar", "=BADSCALAR()"], ["BrokenArray", "=BADARRAY()"], ["BrokenUndefined", "=BADUNDEFINED()"]])
      expect((await session.execute({kind: "name.setFormula", name, sheetId, baseCell: cell, refersTo})).status).toBe("committed");
    const before = session.snapshot(), original = getWorkbookNamedRangeManagerReadModel(before);
    expect(original.items).toHaveLength(3);
    for (const item of original.items) expect(item).toMatchObject({value: "#VALUE!", hasError: true, valueUnavailable: false, hasReferenceError: false});
    expect(session.snapshot()).toBe(before);
    expect((await session.execute({kind: "name.setFormula", name: "BrokenScalar", sheetId, baseCell: cell, refersTo: "=3"})).status).toBe("committed");
    expect(getWorkbookNamedRangeManagerReadModel(session.snapshot()).items.find(item => item.name === "BrokenScalar"))
      .toMatchObject({value: "3", hasError: false, valueUnavailable: false});
    await session.undo();
    expect(getWorkbookNamedRangeManagerReadModel(session.snapshot()).items).toEqual(original.items);
  } finally {session.dispose();}
});
