import {ownData} from "./owned-data";

/** An immutable program capability. Its representation stays module-private. */
export interface StoredFormulaProgram {readonly kind: "compiled" | "invalid"}
const packets = new WeakMap<object, unknown>();
export function isStoredProgramRoot(value: object): boolean {return packets.has(value);}
export function createStoredProgramRoot(kind: StoredFormulaProgram["kind"], packet: unknown): StoredFormulaProgram {
  const root = ownData({kind}); packets.set(root, packet); return root;
}
export function storedProgramPacket(root: StoredFormulaProgram): unknown {
  if (!packets.has(root)) throw TypeError("Expected an owned stored program.");
  return packets.get(root);
}
/** Only the first seal transfers draft channels into their immutable block. */
export function transferStoredProgramPacket(root: StoredFormulaProgram, expected: unknown, next: unknown): void {
  if (packets.get(root) !== expected) throw Error("Stored program draft was already transferred.");
  packets.set(root, next);
}
