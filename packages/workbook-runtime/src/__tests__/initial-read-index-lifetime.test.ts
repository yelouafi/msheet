import {expect, it} from "vitest";
import {InitialReadIndexBuilder} from "../internal/read-index";
import {ownData} from "../internal/owned-data";

function populate(builder: InitialReadIndexBuilder) {
  const owners: WeakRef<object>[] = [];
  for (let row = 0; row < 300; row++) {
    const owner = ownData({sheetId: "owner", row, col: 0});
    owners.push(new WeakRef(owner));
    builder.update(owner, undefined, {values: [{sheet: "S", top: 300 - row, bottom: 400, left: row % 9, right: 20}],
      inputs: [], occupancy: [], functions: [], names: [], tables: [], visibility: []});
  }
  return owners;
}
function drain(builder: InitialReadIndexBuilder) {
  const plan = builder.planFinish();
  let pauses = 0;
  while (!plan.next().done) pauses++;
  return pauses;
}

it.each([
  {phase: "collection", method: "discard"}, {phase: "before", method: "return"}, {phase: "before", method: "throw"},
  {phase: "first", method: "discard"}, {phase: "last", method: "return"}, {phase: "last", method: "throw"},
  {phase: "finish", method: "finish"},
])("releases staging on $method at $phase while the builder and plan remain alive", async ({phase, method}) => {
  const v8Module = "node:v8", vmModule = "node:vm", timersModule = "node:timers/promises";
  const {setFlagsFromString} = await import(v8Module), {runInNewContext} = await import(vmModule), {setImmediate: nextJob} = await import(timersModule);
  setFlagsFromString("--expose-gc"); const collect = runInNewContext("gc") as () => void;
  const control = new InitialReadIndexBuilder({}); populate(control);
  const pauses = drain(control); expect(pauses).toBeGreaterThan(10);
  const builder = new InitialReadIndexBuilder({}), references = populate(builder);
  const plan = phase === "collection" ? undefined : builder.planFinish();
  if (phase === "first" || phase === "last") {
    for (let step = 0; step < (phase === "last" ? pauses - 1 : 1); step++) expect(plan!.next().done).toBe(false);
  }
  if (method === "discard") builder.discard();
  else if (method === "return") plan!.return({});
  else if (method === "throw") expect(() => plan!.throw(Error("cancel initial index"))).toThrow("cancel initial index");
  else while (!plan!.next().done) { /* Drop every yielded/completed result. */ }
  for (let pass = 0; pass < 5; pass++) {await nextJob(); collect();}
  expect(references).toHaveLength(300);
  for (const reference of references) expect(reference.deref()).toBeUndefined();
  expect(() => builder.update({sheetId: "owner", row: 400, col: 0}, undefined, undefined)).toThrow("closed");
  expect(plan?.next().done ?? true).toBe(true);
});
