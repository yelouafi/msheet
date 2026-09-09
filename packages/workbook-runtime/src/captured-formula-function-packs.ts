import type {FormulaFunctionPack} from "@msheet/formula/function-pack";
import {createFormulaEnvironment} from "./formula-environment";
import {ownData} from "./internal/owned-data";

declare const capturedPacksBrand: unique symbol;
/** Owned host functions, without any workbook state or publication authority.
 * The capability can pass through a data-only session submission queue. */
export interface WorkbookFormulaFunctionPacks {readonly [capturedPacksBrand]: true}

const environments = new WeakMap<WorkbookFormulaFunctionPacks, ReturnType<typeof createFormulaEnvironment>>();

export function captureWorkbookFormulaFunctionPacks(packs: readonly FormulaFunctionPack[]): WorkbookFormulaFunctionPacks {
  const registry = createFormulaEnvironment(packs);
  const captured = ownData({}) as WorkbookFormulaFunctionPacks;
  environments.set(captured, registry);
  return captured;
}

/** Package-private resolution; fabricated or serialized copies grant nothing. */
export function resolveCapturedFormulaFunctionPacks(captured: WorkbookFormulaFunctionPacks) {
  const registry = captured && environments.get(captured);
  if (!registry) throw new TypeError("Expected captured host formula-function packs.");
  return registry;
}
